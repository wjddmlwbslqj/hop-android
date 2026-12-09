/**
 * Read aloud for the slide workspace: composes the pure session, the shared speech engine, the bar and the canvas
 * highlight. Reads the ACTIVE slide (title, body, tables, charts, optionally the notes) one sentence at a time and
 * can step to the next / previous slide. It never edits the deck.
 *
 *  - stops when the slide or the deck changes under it (not when the session itself moves to the next slide) and
 *    when the workspace is hidden / destroyed, so nothing keeps talking in the background;
 *  - the engine is created on first use and probes `speechSynthesis` / the Android bridge at that moment;
 *    without either the bar shows a clear message instead of pretending to read;
 *  - speed, notes and voice are remembered (localStorage, failures ignored).
 * The document read-aloud (`host/wordcraft/read-aloud.ts`) is deliberately untouched: it is coupled to the wasm caret.
 */
import { getLocale, t } from '../../hop-i18n';
import {
  browserSpeechEnvironment, createSpeechEngine, speechLangTag,
  type SpeechEngine, type SpeechEnvironment,
} from '../../host/bridges/speech-engine';
import type { PresentationDeck } from '../model/slide-model';
import { collectSlideSegments } from '../model/slide-speech-source';
import { loadSpeechPrefs, saveSpeechPrefs, type PrefsStorageLike, type SpeechPrefs } from '../model/speech-prefs';
import { createSpeechSession, type SessionEngine, type SpeechSession, type SpeechSessionState } from '../model/speech-session';
import type { SlideHostChangeReason } from './slide-host-state';
import { createSpeechBar, type SpeechBar } from './slide-speech-bar';
import { createSpeechHighlighter, type SpeechHighlighter } from './slide-speech-highlight';

export interface SlideReaderDeps {
  getDeck(): PresentationDeck;
  /** make slide `index` the active one and re-render, synchronously */
  activateSlide(index: number): void;
  /** the canvas viewport (holds the main stage) */
  viewport: HTMLElement;
  notesBar: HTMLElement;
  /** test seams */
  storage?: PrefsStorageLike | null;
  environment?: () => SpeechEnvironment;
  locale?: () => string;
}

export interface SlideReader {
  /** put the bar into the workspace, right before `before` (the status bar) */
  mount(parent: HTMLElement, before: HTMLElement): void;
  /** read the active slide; false when nothing could be started (the bar then shows why) */
  start(): boolean;
  stop(): void;
  isReading(): boolean;
  getState(): SpeechSessionState;
  onHostChange(reason: SlideHostChangeReason): void;
  destroy(): void;
}

function defaultStorage(): PrefsStorageLike | null {
  try {
    return globalThis.localStorage ?? null;
  } catch {
    return null;
  }
}

export function createSlideReader(deps: SlideReaderDeps): SlideReader {
  const storage = deps.storage === undefined ? defaultStorage() : deps.storage;
  const locale = deps.locale ?? getLocale;
  let prefs: SpeechPrefs = loadSpeechPrefs(storage);
  let engine: SpeechEngine | null = null;
  let unsubscribeVoices: (() => void) | null = null;
  let session: SpeechSession | null = null;
  let bar: SpeechBar | null = null;
  const highlighter: SpeechHighlighter = createSpeechHighlighter({ viewport: deps.viewport, notesBar: deps.notesBar });

  const refreshVoices = () => {
    if (!engine || !bar) return;
    bar.setVoices(engine.listVoices().map((v) => ({ name: v.name, label: v.name })), prefs.voiceName);
  };

  const ensureEngine = (): SpeechEngine => {
    if (!engine) {
      engine = createSpeechEngine((deps.environment ?? browserSpeechEnvironment)(), { lang: speechLangTag(locale()), voiceName: prefs.voiceName });
      unsubscribeVoices = engine.onVoicesChanged(refreshVoices);
    }
    engine.configure({ lang: speechLangTag(locale()), voiceName: prefs.voiceName });
    return engine;
  };

  // the session talks to a lazy engine: nothing is probed until somebody presses "read aloud"
  const lazyEngine: SessionEngine = {
    get available() {
      const e = ensureEngine();
      refreshVoices();
      return e.available;
    },
    speak: (text, options, handlers) => ensureEngine().speak(text, options, handlers),
    cancel: () => engine?.cancel(),
  };

  const remember = (patch: Partial<SpeechPrefs>) => {
    prefs = { ...prefs, ...patch };
    saveSpeechPrefs(storage, prefs);
  };

  const getSession = (): SpeechSession => {
    session ??= createSpeechSession({
      engine: lazyEngine,
      slideCount: () => deps.getDeck().slides.length,
      activeSlide: () => deps.getDeck().activeSlideIndex,
      buildSegments: (index, includeNotes) => collectSlideSegments(deps.getDeck(), index, { includeNotes, tr: t }),
      goToSlide: (index) => deps.activateSlide(index),
      onState: (state) => bar?.render(state),
      onHighlight: (target) => highlighter.set(target),
      initial: { rate: prefs.rate, includeNotes: prefs.includeNotes },
    });
    return session;
  };

  const reader: SlideReader = {
    mount(parent, before) {
      bar = createSpeechBar({
        prev: () => { getSession().prevSlide(); },
        next: () => { getSession().nextSlide(); },
        toggle: () => getSession().togglePause(),
        stop: () => getSession().stop(),
        setRate: (rate) => {
          getSession().setRate(rate);
          remember({ rate: getSession().getState().rate });
        },
        setIncludeNotes: (include) => {
          getSession().setIncludeNotes(include);
          remember({ includeNotes: include });
        },
        setVoice: (name) => {
          remember({ voiceName: name });
          engine?.configure({ voiceName: name });
          // the sentence being read keeps its voice; the next one uses the new choice
        },
      });
      parent.insertBefore(bar.element, before);
    },
    start() {
      return getSession().start();
    },
    stop() {
      session?.stop();
    },
    isReading: () => session?.getState().phase === 'playing',
    getState: () => getSession().getState(),
    onHostChange(reason) {
      if (!session || !session.getState().visible) return;
      if (reason === 'slide') session.onHostSlideChanged();
      else if (reason === 'deck') session.stop();
    },
    destroy() {
      session?.destroy();
      unsubscribeVoices?.();
      engine?.destroy();
      highlighter.destroy();
      bar?.destroy();
      session = null;
      engine = null;
      bar = null;
    },
  };
  return reader;
}
