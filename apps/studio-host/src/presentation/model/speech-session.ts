/**
 * Read-aloud session of the slide workspace (pure state machine, no DOM, no timers).
 *
 * One session reads ONE slide at a time, sentence by sentence. The engine (Web Speech or the Android bridge) is
 * injected and only has to speak one string and say when it is done; this module owns ordering, pause / resume,
 * next / previous slide, "the slide changed under me" and stale callbacks.
 *
 * Every `speak` gets a fresh token. A callback of an older token (the utterance was cancelled, paused or replaced) is
 * ignored, so a late `onend` of a cancelled utterance can never advance the reading.
 */

export interface SessionSegment {
  text: string;
  part: string;
  elementId: string | null;
}

export interface SessionEngine {
  readonly available: boolean;
  speak(text: string, options: { rate: number }, handlers: { onEnd(): void; onError(): void }): void;
  cancel(): void;
}

export type SpeechPhase = 'idle' | 'playing' | 'paused';
export type SpeechNotice = 'done' | 'empty' | 'unsupported' | 'failed' | null;

export interface SpeechSessionState {
  /** the bar is shown (reading, paused, or a notice is on display) */
  visible: boolean;
  phase: SpeechPhase;
  notice: SpeechNotice;
  slideIndex: number;
  slideCount: number;
  /** 0-based index of the sentence being read */
  segmentIndex: number;
  segmentCount: number;
  text: string;
  part: string | null;
  elementId: string | null;
  rate: number;
  includeNotes: boolean;
}

export interface SpeechSessionDeps {
  engine: SessionEngine;
  slideCount(): number;
  activeSlide(): number;
  buildSegments(slideIndex: number, includeNotes: boolean): readonly SessionSegment[];
  /** Synchronously make `index` the active slide (the host re-renders). */
  goToSlide(index: number): void;
  onState(state: SpeechSessionState): void;
  /** What is being read right now (null elementId: a label, the notes, or nothing). */
  onHighlight(target: { elementId: string | null; part: string | null } | null): void;
  initial?: { rate?: number; includeNotes?: boolean };
}

export interface SpeechSession {
  getState(): SpeechSessionState;
  /** Read the active slide from the top. False when nothing was started (unsupported / empty). */
  start(): boolean;
  /** playing -> paused, paused -> playing (re-reads the current sentence), idle with the bar open -> start. */
  togglePause(): void;
  /** Stop and hide the bar. */
  stop(): void;
  /** Move to the adjacent slide and read it (stays paused when paused). False when there is no such slide. */
  nextSlide(): boolean;
  prevSlide(): boolean;
  setRate(rate: number): void;
  setIncludeNotes(include: boolean): void;
  /** The host reports that the active slide / deck changed; stops unless the session itself caused it. */
  onHostSlideChanged(): void;
  destroy(): void;
}

export const SPEECH_RATES: readonly number[] = [0.75, 1, 1.25, 1.5, 1.75, 2];
export const MIN_RATE = 0.5;
export const MAX_RATE = 3;

export function clampRate(rate: number): number {
  return Number.isFinite(rate) ? Math.min(MAX_RATE, Math.max(MIN_RATE, rate)) : 1;
}

export function createSpeechSession(deps: SpeechSessionDeps): SpeechSession {
  let state: SpeechSessionState = {
    visible: false, phase: 'idle', notice: null, slideIndex: 0, slideCount: 0, segmentIndex: 0, segmentCount: 0,
    text: '', part: null, elementId: null,
    rate: clampRate(deps.initial?.rate ?? 1), includeNotes: deps.initial?.includeNotes ?? true,
  };
  let segments: readonly SessionSegment[] = [];
  let token = 0;
  let navigating = false;
  let destroyed = false;

  const set = (patch: Partial<SpeechSessionState>): void => {
    state = { ...state, ...patch };
    deps.onState({ ...state });
  };
  const halt = (): void => {
    token += 1;
    try { deps.engine.cancel(); } catch { /* an engine that cannot cancel is already silent */ }
  };
  const clearHighlight = (): void => deps.onHighlight(null);

  const load = (slideIndex: number): void => {
    try {
      segments = deps.buildSegments(slideIndex, state.includeNotes);
    } catch {
      segments = [];
    }
    set({ slideIndex, slideCount: deps.slideCount(), segmentIndex: 0, segmentCount: segments.length, text: '', part: null, elementId: null });
  };

  /** Show the sentence at `segmentIndex` (text + highlight) without speaking it. */
  const show = (): SessionSegment | null => {
    const seg = segments[state.segmentIndex];
    if (!seg) return null;
    set({ text: seg.text, part: seg.part, elementId: seg.elementId });
    deps.onHighlight({ elementId: seg.elementId, part: seg.part });
    return seg;
  };

  const finish = (notice: SpeechNotice): void => {
    halt();
    clearHighlight();
    set({ phase: 'idle', notice, text: '', part: null, elementId: null, segmentIndex: 0 });
  };

  const speakCurrent = (): void => {
    const mine = ++token;
    const seg = show();
    if (!seg) { finish('done'); return; }
    set({ phase: 'playing', notice: null });
    const handlers = {
      onEnd: () => { if (mine === token && !destroyed) advance(); },
      onError: () => { if (mine === token && !destroyed) finish('failed'); },
    };
    try {
      deps.engine.speak(seg.text, { rate: state.rate }, handlers);
    } catch {
      if (mine === token) finish('failed');
    }
  };

  function advance(): void {
    if (state.segmentIndex + 1 < segments.length) {
      set({ segmentIndex: state.segmentIndex + 1 });
      speakCurrent();
    } else {
      finish('done');
    }
  }

  /** Load `slideIndex`; read it, or park on its first sentence when `paused`. Empty slides show a notice. */
  const open = (slideIndex: number, paused: boolean): void => {
    halt();
    load(slideIndex);
    if (segments.length === 0) {
      clearHighlight();
      set({ visible: true, phase: 'idle', notice: 'empty' });
    } else if (paused) {
      set({ visible: true, phase: 'paused', notice: null });
      show();
    } else {
      set({ visible: true, notice: null });
      speakCurrent();
    }
  };

  const start = (): boolean => {
    if (destroyed) return false;
    if (!deps.engine.available) {
      halt();
      clearHighlight();
      set({ visible: true, phase: 'idle', notice: 'unsupported', slideIndex: deps.activeSlide(), slideCount: deps.slideCount(), segmentCount: 0, text: '' });
      return false;
    }
    open(deps.activeSlide(), false);
    return segments.length > 0;
  };

  const stop = (): void => {
    if (destroyed) return;
    halt();
    clearHighlight();
    segments = [];
    set({ visible: false, phase: 'idle', notice: null, text: '', part: null, elementId: null, segmentIndex: 0, segmentCount: 0 });
  };

  const go = (delta: 1 | -1): boolean => {
    const target = state.slideIndex + delta;
    if (destroyed || !state.visible || target < 0 || target >= deps.slideCount()) return false;
    const paused = state.phase === 'paused';
    navigating = true;
    try { deps.goToSlide(target); } finally { navigating = false; }
    open(target, paused);
    return true;
  };

  return {
    getState: () => ({ ...state }),
    start,
    stop,
    togglePause() {
      if (destroyed || !state.visible) return;
      if (state.phase === 'playing') {
        halt();
        set({ phase: 'paused' });
      } else if (state.phase === 'paused') {
        speakCurrent();
      } else {
        start();
      }
    },
    nextSlide: () => go(1),
    prevSlide: () => go(-1),
    setRate(rate) {
      set({ rate: clampRate(rate) });
      if (state.phase === 'playing') { halt(); speakCurrent(); }
    },
    setIncludeNotes(include) {
      set({ includeNotes: include });
      if (destroyed || !state.visible || state.phase === 'idle') return;
      open(state.slideIndex, state.phase === 'paused');
    },
    onHostSlideChanged() {
      if (destroyed || navigating || !state.visible) return;
      if (deps.activeSlide() !== state.slideIndex) stop();
    },
    destroy() {
      if (destroyed) return;
      halt();
      clearHighlight();
      destroyed = true;
    },
  };
}
