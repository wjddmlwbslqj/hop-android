/**
 * Text-to-speech engine adapter shared by the read-aloud players of the workspaces that have no document caret
 * (slides today, sheets later). One utterance at a time: `speak` says a short string and reports `onEnd` / `onError`.
 *
 *  - Android: the native `__HOP_ANDROID__.speakText` bridge (the WebView's own speechSynthesis is unreliable); the
 *    bridge reports "done" through the `hop-android-tts-done` window event but cannot tell which utterance ended, so
 *    only one native utterance is ever outstanding and a `done` without one is ignored;
 *  - everywhere else: `window.speechSynthesis` with the voice picked by UI language;
 *  - neither: `available` is false and the caller shows a message instead of pretending to read.
 *
 * Two safety timers keep a broken engine from freezing the UI: the web engine must report `start` within
 * `START_TIMEOUT_MS`, and every utterance has a generous upper bound (`estimateMaxSpeakMs`) after which it is treated
 * as finished (native TTS reports nothing when the engine failed to initialise).
 * No document text is ever logged. This module imports nothing from the upstream.
 */
import {
  speakTextOnAndroid,
  stopSpeakingOnAndroid,
  subscribeAndroidTtsDone,
} from '../../core/android-bridge';
import { detectDesktopPlatform } from '../../core/platform';

export interface SpeechVoiceLike {
  name: string;
  lang: string;
  default?: boolean;
  localService?: boolean;
}

export interface SpeechUtteranceLike {
  text: string;
  lang: string;
  rate: number;
  voice: SpeechVoiceLike | null;
  onstart: ((event: unknown) => void) | null;
  onend: ((event: unknown) => void) | null;
  onerror: ((event: { error?: string }) => void) | null;
}

export interface SpeechSynthLike {
  speak(utterance: SpeechUtteranceLike): void;
  cancel(): void;
  getVoices(): SpeechVoiceLike[];
  speaking?: boolean;
  pending?: boolean;
  addEventListener?(type: 'voiceschanged', listener: () => void): void;
  removeEventListener?(type: 'voiceschanged', listener: () => void): void;
}

export interface NativeSpeechLike {
  /** false when the bridge refused the text */
  speak(text: string, rate: number): boolean;
  stop(): void;
  onDone(handler: () => void): () => void;
}

export interface SpeechTimers {
  set(fn: () => void, ms: number): unknown;
  clear(handle: unknown): void;
}

export interface SpeechEnvironment {
  synth: SpeechSynthLike | null;
  createUtterance: ((text: string) => SpeechUtteranceLike) | null;
  native: NativeSpeechLike | null;
  timers: SpeechTimers;
}

export interface SpeechEngineConfig {
  /** BCP 47 tag, e.g. "ko-KR" */
  lang: string;
  /** a voice name chosen by the user; null = best voice for `lang` */
  voiceName: string | null;
}

export interface SpeechEngine {
  readonly available: boolean;
  configure(config: Partial<SpeechEngineConfig>): void;
  speak(text: string, options: { rate: number }, handlers: { onEnd(): void; onError(): void }): void;
  cancel(): void;
  /** voices for the configured language (empty on Android / when the engine lists none) */
  listVoices(): SpeechVoiceLike[];
  onVoicesChanged(listener: () => void): () => void;
  destroy(): void;
}

export const START_TIMEOUT_MS = 6000;

export function speechLangTag(uiLang: string): string {
  return uiLang.toLowerCase().startsWith('ko') ? 'ko-KR' : 'en-US';
}

/** Upper bound for one utterance: 5 s + 0.3 s per character at normal speed. */
export function estimateMaxSpeakMs(text: string, rate: number): number {
  const safeRate = Number.isFinite(rate) && rate > 0 ? rate : 1;
  return Math.round(5000 + (Array.from(text).length * 300) / safeRate);
}

const primary = (tag: string): string => tag.toLowerCase().replace('_', '-').split('-')[0];

export function voicesForLang(voices: readonly SpeechVoiceLike[], lang: string): SpeechVoiceLike[] {
  const want = primary(lang);
  return voices.filter((v) => primary(v.lang || '') === want);
}

/** The named voice when it exists, else the best voice of the language (exact region, default, local), else null. */
export function pickVoice(voices: readonly SpeechVoiceLike[], lang: string, preferredName: string | null): SpeechVoiceLike | null {
  if (preferredName) {
    const named = voices.find((v) => v.name === preferredName);
    if (named) return named;
  }
  const candidates = voicesForLang(voices, lang);
  if (candidates.length === 0) return null;
  const exact = candidates.filter((v) => v.lang.toLowerCase().replace('_', '-') === lang.toLowerCase());
  const pool = exact.length > 0 ? exact : candidates;
  return pool.find((v) => v.default) ?? pool.find((v) => v.localService) ?? pool[0];
}

interface Pending {
  handlers: { onEnd(): void; onError(): void };
  /** web speech: waiting for the browser to flush the cancelled utterance before the next one starts */
  flushTimer: unknown;
  startTimer: unknown;
  endTimer: unknown;
  native: boolean;
}

/** Browsers drop an utterance that is spoken in the same tick as `cancel()`. */
export const FLUSH_DELAY_MS = 60;

export function createSpeechEngine(env: SpeechEnvironment, initial: Partial<SpeechEngineConfig> = {}): SpeechEngine {
  const config: SpeechEngineConfig = { lang: initial.lang ?? 'en-US', voiceName: initial.voiceName ?? null };
  let pending: Pending | null = null;
  let unsubscribeDone: (() => void) | null = null;

  const webAvailable = (): boolean => Boolean(env.synth && env.createUtterance);
  const clearTimers = (p: Pending): void => {
    for (const key of ['flushTimer', 'startTimer', 'endTimer'] as const) {
      if (p[key] !== null) env.timers.clear(p[key]);
      p[key] = null;
    }
  };
  /** Silence whatever `p` started (best effort). */
  const silence = (native: boolean): void => {
    try {
      if (native) env.native?.stop();
      else env.synth?.cancel();
    } catch { /* an engine that cannot be stopped is already quiet */ }
  };
  const settle = (p: Pending, outcome: 'end' | 'error', stopEngine: boolean): void => {
    if (pending !== p) return;
    pending = null;
    clearTimers(p);
    if (stopEngine) silence(p.native);
    if (outcome === 'end') p.handlers.onEnd();
    else p.handlers.onError();
  };
  /** Returns true when an utterance was cut off (the web synthesizer then needs a moment before the next one). */
  const cancelPending = (): boolean => {
    const p = pending;
    pending = null;
    if (p) clearTimers(p);
    if (p) silence(p.native);
    else if (env.synth?.speaking) silence(false);
    return Boolean(p) || Boolean(env.synth?.speaking);
  };
  const cancel = (): void => { cancelPending(); };

  const ensureDoneSubscription = (): void => {
    if (unsubscribeDone || !env.native) return;
    unsubscribeDone = env.native.onDone(() => {
      if (pending?.native) settle(pending, 'end', false);
    });
  };

  const speakNative = (text: string, rate: number, p: Pending): boolean => {
    if (!env.native) return false;
    ensureDoneSubscription();
    let accepted = false;
    try { accepted = env.native.speak(text, rate); } catch { accepted = false; }
    p.native = accepted;
    return accepted;
  };

  const startUtterance = (synth: SpeechSynthLike, text: string, rate: number, p: Pending): void => {
    p.flushTimer = null;
    if (pending !== p || !env.createUtterance) return;
    try {
      const utterance = env.createUtterance(text);
      utterance.lang = config.lang;
      utterance.rate = rate;
      utterance.voice = pickVoice(synth.getVoices(), config.lang, config.voiceName);
      utterance.onstart = () => {
        if (pending !== p || p.startTimer === null) return;
        env.timers.clear(p.startTimer);
        p.startTimer = null;
        p.endTimer = env.timers.set(() => settle(p, 'end', true), estimateMaxSpeakMs(text, rate));
      };
      utterance.onend = () => settle(p, 'end', false);
      utterance.onerror = (event) => {
        // "canceled" / "interrupted" come from our own cancel(): `pending` has moved on by then.
        if (event?.error === 'canceled' || event?.error === 'interrupted') return;
        settle(p, 'error', true);
      };
      p.startTimer = env.timers.set(() => settle(p, 'error', true), START_TIMEOUT_MS);
      synth.speak(utterance);
    } catch {
      settle(p, 'error', true);
    }
  };

  const speakWeb = (text: string, rate: number, p: Pending, flushed: boolean): boolean => {
    const synth = env.synth;
    if (!synth || !env.createUtterance) return false;
    try {
      const busy = flushed || Boolean(synth.speaking || synth.pending);
      if (busy && !flushed) synth.cancel();
      if (busy) p.flushTimer = env.timers.set(() => startUtterance(synth, text, rate, p), FLUSH_DELAY_MS);
      else startUtterance(synth, text, rate, p);
      return true;
    } catch {
      return false;
    }
  };

  return {
    get available() {
      return env.native !== null || webAvailable();
    },
    configure(patch) {
      if (patch.lang !== undefined) config.lang = patch.lang;
      if (patch.voiceName !== undefined) config.voiceName = patch.voiceName;
    },
    speak(text, options, handlers) {
      const flushed = cancelPending();
      const p: Pending = { handlers, flushTimer: null, startTimer: null, endTimer: null, native: false };
      pending = p;
      const rate = Number.isFinite(options.rate) && options.rate > 0 ? options.rate : 1;
      if (!speakNative(text, rate, p) && !speakWeb(text, rate, p, flushed)) {
        settle(p, 'error', false);
        return;
      }
      // Native TTS reports nothing when it failed to initialise; the web engine arms this timer on `start`.
      if (pending === p && p.native) p.endTimer = env.timers.set(() => settle(p, 'end', true), estimateMaxSpeakMs(text, rate));
    },
    cancel,
    listVoices() {
      if (env.native) return [];
      try { return voicesForLang(env.synth?.getVoices() ?? [], config.lang); } catch { return []; }
    },
    onVoicesChanged(listener) {
      const synth = env.synth;
      if (!synth?.addEventListener) return () => {};
      synth.addEventListener('voiceschanged', listener);
      return () => synth.removeEventListener?.('voiceschanged', listener);
    },
    destroy() {
      cancel();
      unsubscribeDone?.();
      unsubscribeDone = null;
    },
  };
}

/** The real environment of this window; every part is optional and probed at call time. */
export function browserSpeechEnvironment(): SpeechEnvironment {
  const win = typeof window === 'undefined' ? null : (window as unknown as Record<string, unknown>);
  const synth = (win?.speechSynthesis ?? null) as SpeechSynthLike | null;
  const Ctor = win?.SpeechSynthesisUtterance as (new (text: string) => SpeechUtteranceLike) | undefined;
  const androidBridge = win?.__HOP_ANDROID__ as { speakText?: unknown } | undefined;
  const native: NativeSpeechLike | null =
    detectDesktopPlatform() === 'android' && typeof androidBridge?.speakText === 'function'
      ? {
          speak: (text, rate) => speakTextOnAndroid(text, rate),
          stop: () => { stopSpeakingOnAndroid(); },
          onDone: (handler) => subscribeAndroidTtsDone(handler),
        }
      : null;
  return {
    synth,
    createUtterance: Ctor ? (text) => new Ctor(text) : null,
    native,
    timers: {
      set: (fn, ms) => globalThis.setTimeout(fn, ms),
      clear: (handle) => globalThis.clearTimeout(handle as ReturnType<typeof setTimeout>),
    },
  };
}
