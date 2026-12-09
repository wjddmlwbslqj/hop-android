import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
  FLUSH_DELAY_MS, START_TIMEOUT_MS, createSpeechEngine, estimateMaxSpeakMs, pickVoice, speechLangTag, voicesForLang,
  type NativeSpeechLike, type SpeechEnvironment, type SpeechSynthLike, type SpeechUtteranceLike, type SpeechVoiceLike,
} from './speech-engine';

class FakeUtterance implements SpeechUtteranceLike {
  lang = '';
  rate = 1;
  voice: SpeechVoiceLike | null = null;
  onstart: SpeechUtteranceLike['onstart'] = null;
  onend: SpeechUtteranceLike['onend'] = null;
  onerror: SpeechUtteranceLike['onerror'] = null;
  constructor(public text: string) {}
}

class FakeSynth implements SpeechSynthLike {
  spoken: FakeUtterance[] = [];
  cancels = 0;
  speaking = false;
  pending = false;
  voices: SpeechVoiceLike[] = [];
  listeners: Array<() => void> = [];
  speak(u: SpeechUtteranceLike): void { this.spoken.push(u as FakeUtterance); this.speaking = true; }
  cancel(): void { this.cancels += 1; this.speaking = false; }
  getVoices(): SpeechVoiceLike[] { return this.voices; }
  addEventListener(_t: 'voiceschanged', l: () => void): void { this.listeners.push(l); }
  removeEventListener(_t: 'voiceschanged', l: () => void): void { this.listeners = this.listeners.filter((x) => x !== l); }
  get last(): FakeUtterance { return this.spoken[this.spoken.length - 1]; }
}

function webEnv(synth = new FakeSynth()): { env: SpeechEnvironment; synth: FakeSynth } {
  const env: SpeechEnvironment = {
    synth,
    createUtterance: (text) => new FakeUtterance(text),
    native: null,
    timers: { set: (fn, ms) => setTimeout(fn, ms), clear: (h) => clearTimeout(h as ReturnType<typeof setTimeout>) },
  };
  return { env, synth };
}

class FakeNative implements NativeSpeechLike {
  spoken: Array<{ text: string; rate: number }> = [];
  stops = 0;
  accept = true;
  done: Array<() => void> = [];
  speak(text: string, rate: number): boolean { if (this.accept) this.spoken.push({ text, rate }); return this.accept; }
  stop(): void { this.stops += 1; }
  onDone(handler: () => void): () => void { this.done.push(handler); return () => { this.done = this.done.filter((h) => h !== handler); }; }
  fireDone(): void { this.done.slice().forEach((h) => h()); }
}

const handlers = () => ({ onEnd: vi.fn(), onError: vi.fn() });

beforeEach(() => { vi.useFakeTimers(); });
afterEach(() => { vi.useRealTimers(); });

describe('voice selection', () => {
  const voices: SpeechVoiceLike[] = [
    { name: 'A', lang: 'en-GB' },
    { name: 'B', lang: 'ko-KR', localService: true },
    { name: 'C', lang: 'ko_KR', default: true },
    { name: 'D', lang: 'en-US' },
  ];

  it('maps the UI language to a BCP 47 tag', () => {
    expect(speechLangTag('ko')).toBe('ko-KR');
    expect(speechLangTag('en')).toBe('en-US');
    expect(speechLangTag('fr')).toBe('en-US');
  });

  it('lists voices of the language only (tolerating underscores)', () => {
    expect(voicesForLang(voices, 'ko-KR').map((v) => v.name)).toEqual(['B', 'C']);
    expect(voicesForLang(voices, 'en-US').map((v) => v.name)).toEqual(['A', 'D']);
  });

  it('prefers the named voice, then the exact-region default / local voice, else null', () => {
    expect(pickVoice(voices, 'ko-KR', 'A')?.name).toBe('A');
    expect(pickVoice(voices, 'ko-KR', 'Missing')?.name).toBe('C');
    expect(pickVoice(voices, 'en-US', null)?.name).toBe('D');
    expect(pickVoice(voices, 'ja-JP', null)).toBeNull();
    expect(pickVoice([], 'ko-KR', null)).toBeNull();
  });

  it('bounds one utterance by its length and rate', () => {
    expect(estimateMaxSpeakMs('가'.repeat(100), 1)).toBe(35000);
    expect(estimateMaxSpeakMs('가'.repeat(100), 2)).toBe(20000);
    expect(estimateMaxSpeakMs('x', Number.NaN)).toBe(5300);
  });
});

describe('web speech engine', () => {
  it('speaks with the UI language, the best voice and the rate, and reports the end', () => {
    const { env, synth } = webEnv();
    synth.voices = [{ name: 'Korean', lang: 'ko-KR' }, { name: 'English', lang: 'en-US' }];
    const engine = createSpeechEngine(env, { lang: 'ko-KR' });
    const h = handlers();
    engine.speak('안녕하세요', { rate: 1.25 }, h);
    expect(synth.last).toMatchObject({ text: '안녕하세요', lang: 'ko-KR', rate: 1.25 });
    expect(synth.last.voice?.name).toBe('Korean');
    synth.last.onstart?.({});
    synth.last.onend?.({});
    expect(h.onEnd).toHaveBeenCalledTimes(1);
    expect(h.onError).not.toHaveBeenCalled();
    vi.advanceTimersByTime(120000);
    expect(h.onEnd).toHaveBeenCalledTimes(1);
  });

  it('honours configure() for language and a user chosen voice', () => {
    const { env, synth } = webEnv();
    synth.voices = [{ name: 'K1', lang: 'ko-KR' }, { name: 'K2', lang: 'ko-KR' }, { name: 'E1', lang: 'en-US' }];
    const engine = createSpeechEngine(env, { lang: 'en-US' });
    engine.configure({ lang: 'ko-KR', voiceName: 'K2' });
    engine.speak('x', { rate: 1 }, handlers());
    expect(synth.last.voice?.name).toBe('K2');
    expect(engine.listVoices().map((v) => v.name)).toEqual(['K1', 'K2']);
  });

  it('flushes a busy synthesizer before speaking the next utterance (no same-tick speak after cancel)', () => {
    const { env, synth } = webEnv();
    const engine = createSpeechEngine(env);
    engine.speak('one', { rate: 1 }, handlers());
    engine.speak('two', { rate: 1 }, handlers());
    expect(synth.cancels).toBeGreaterThan(0);
    expect(synth.spoken.map((u) => u.text)).toEqual(['one']);
    vi.advanceTimersByTime(FLUSH_DELAY_MS + 1);
    expect(synth.spoken.map((u) => u.text)).toEqual(['one', 'two']);
  });

  it('ignores events of a cancelled utterance', () => {
    const { env, synth } = webEnv();
    const engine = createSpeechEngine(env);
    const h = handlers();
    engine.speak('one', { rate: 1 }, h);
    const first = synth.last;
    first.onstart?.({});
    engine.cancel();
    first.onerror?.({ error: 'canceled' });
    first.onend?.({});
    vi.advanceTimersByTime(120000);
    expect(h.onEnd).not.toHaveBeenCalled();
    expect(h.onError).not.toHaveBeenCalled();
  });

  it('cancel while the flush delay is pending never speaks the stale text', () => {
    const { env, synth } = webEnv();
    const engine = createSpeechEngine(env);
    engine.speak('one', { rate: 1 }, handlers());
    engine.speak('two', { rate: 1 }, handlers());
    engine.cancel();
    vi.advanceTimersByTime(1000);
    expect(synth.spoken.map((u) => u.text)).toEqual(['one']);
  });

  it('reports a real error, but not canceled / interrupted', () => {
    const { env, synth } = webEnv();
    const engine = createSpeechEngine(env);
    const h = handlers();
    engine.speak('x', { rate: 1 }, h);
    synth.last.onerror?.({ error: 'interrupted' });
    expect(h.onError).not.toHaveBeenCalled();
    synth.last.onerror?.({ error: 'synthesis-failed' });
    expect(h.onError).toHaveBeenCalledTimes(1);
    expect(synth.cancels).toBeGreaterThan(0);
  });

  it('gives up when the engine never starts (silent WebView)', () => {
    const { env } = webEnv();
    const engine = createSpeechEngine(env);
    const h = handlers();
    engine.speak('x', { rate: 1 }, h);
    vi.advanceTimersByTime(START_TIMEOUT_MS - 1);
    expect(h.onError).not.toHaveBeenCalled();
    vi.advanceTimersByTime(2);
    expect(h.onError).toHaveBeenCalledTimes(1);
  });

  it('does not time out once the utterance started, but finishes a stuck one after the upper bound', () => {
    const { env, synth } = webEnv();
    const engine = createSpeechEngine(env);
    const h = handlers();
    engine.speak('short', { rate: 1 }, h);
    synth.last.onstart?.({});
    vi.advanceTimersByTime(START_TIMEOUT_MS + 100);
    expect(h.onError).not.toHaveBeenCalled();
    vi.advanceTimersByTime(estimateMaxSpeakMs('short', 1));
    expect(h.onEnd).toHaveBeenCalledTimes(1);
    expect(synth.cancels).toBeGreaterThan(0);
  });

  it('survives a synthesizer that throws', () => {
    const { env, synth } = webEnv();
    synth.speak = () => { throw new Error('no'); };
    const engine = createSpeechEngine(env);
    const h = handlers();
    expect(() => engine.speak('x', { rate: 1 }, h)).not.toThrow();
    expect(h.onError).toHaveBeenCalledTimes(1);
  });

  it('is unavailable without speechSynthesis and reports an error on speak', () => {
    const env: SpeechEnvironment = { synth: null, createUtterance: null, native: null, timers: { set: setTimeout, clear: clearTimeout as never } };
    const engine = createSpeechEngine(env);
    expect(engine.available).toBe(false);
    const h = handlers();
    engine.speak('x', { rate: 1 }, h);
    expect(h.onError).toHaveBeenCalledTimes(1);
    expect(engine.listVoices()).toEqual([]);
    expect(engine.onVoicesChanged(() => {})).toBeTypeOf('function');
  });

  it('forwards voiceschanged and unsubscribes', () => {
    const { env, synth } = webEnv();
    const engine = createSpeechEngine(env);
    const listener = vi.fn();
    const off = engine.onVoicesChanged(listener);
    synth.listeners.forEach((l) => l());
    expect(listener).toHaveBeenCalledTimes(1);
    off();
    expect(synth.listeners).toHaveLength(0);
  });
});

describe('native (Android) engine', () => {
  const nativeEnv = (native: FakeNative, synth: FakeSynth | null = null): SpeechEnvironment => ({
    synth, createUtterance: synth ? (text) => new FakeUtterance(text) : null, native,
    timers: { set: (fn, ms) => setTimeout(fn, ms), clear: (h) => clearTimeout(h as ReturnType<typeof setTimeout>) },
  });

  it('uses the bridge, ends on the done event and ignores a done without an utterance', () => {
    const native = new FakeNative();
    const engine = createSpeechEngine(nativeEnv(native));
    expect(engine.available).toBe(true);
    const h = handlers();
    native.fireDone();
    engine.speak('안녕', { rate: 1.5 }, h);
    expect(native.spoken).toEqual([{ text: '안녕', rate: 1.5 }]);
    native.fireDone();
    expect(h.onEnd).toHaveBeenCalledTimes(1);
    native.fireDone();
    expect(h.onEnd).toHaveBeenCalledTimes(1);
  });

  it('stops the bridge on cancel and never lets the old done advance the new utterance', () => {
    const native = new FakeNative();
    const engine = createSpeechEngine(nativeEnv(native));
    const a = handlers();
    const b = handlers();
    engine.speak('a', { rate: 1 }, a);
    engine.speak('b', { rate: 1 }, b);
    expect(native.stops).toBeGreaterThan(0);
    engine.cancel();
    native.fireDone();
    expect(a.onEnd).not.toHaveBeenCalled();
    expect(b.onEnd).not.toHaveBeenCalled();
  });

  it('falls back to web speech when the bridge refuses, and errors when there is nothing else', () => {
    const native = new FakeNative();
    native.accept = false;
    const synth = new FakeSynth();
    const withWeb = createSpeechEngine(nativeEnv(native, synth));
    withWeb.speak('x', { rate: 1 }, handlers());
    expect(synth.spoken).toHaveLength(1);
    const bare = createSpeechEngine(nativeEnv(native));
    const h = handlers();
    bare.speak('x', { rate: 1 }, h);
    expect(h.onError).toHaveBeenCalledTimes(1);
  });

  it('moves on after the upper bound when the native engine never reports (TTS not initialised)', () => {
    const native = new FakeNative();
    const engine = createSpeechEngine(nativeEnv(native));
    const h = handlers();
    engine.speak('abc', { rate: 1 }, h);
    vi.advanceTimersByTime(estimateMaxSpeakMs('abc', 1) + 1);
    expect(h.onEnd).toHaveBeenCalledTimes(1);
    expect(native.stops).toBeGreaterThan(0);
  });

  it('lists no voices (the device decides) and stops listening on destroy', () => {
    const native = new FakeNative();
    const engine = createSpeechEngine(nativeEnv(native, new FakeSynth()));
    engine.speak('x', { rate: 1 }, handlers());
    expect(engine.listVoices()).toEqual([]);
    engine.destroy();
    expect(native.done).toHaveLength(0);
  });
});
