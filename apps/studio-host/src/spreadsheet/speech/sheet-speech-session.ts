/**
 * Read-aloud session of the spreadsheet workspace (pure state machine: no DOM, no timers).
 *
 * The same shape as the slide session (`presentation/model/speech-session.ts`) and the same injected engine contract
 * (`SessionEngine`: Web Speech or the Android bridge behind `host/bridges/speech-engine.ts`), but the unit list is
 * FLAT: one utterance per `SheetSpeechUnitInfo` (a row spoken as "header value, header value"), taken once when the
 * reading starts. Next / previous move one unit.
 *
 * Every `speak` gets a fresh token, so the late `onend` of a cancelled utterance can never advance the reading.
 * The host tells the session what happened to the sheet; the policy is here and is testable without a grid:
 *   - the selection changed  -> stop, unless "keep reading" is on (a fixed range keeps going);
 *   - the content changed    -> stop (the rows being read are no longer what the sheet holds);
 *   - the workbook was replaced / the workspace left -> stop, always.
 */
import { SPEECH_RATES, clampRate, type SessionEngine, type SpeechNotice, type SpeechPhase } from '../../presentation/model/speech-session';
import type { SheetSpeechScope, SheetSpeechUnitInfo } from './sheet-speech-source';

export { SPEECH_RATES };

/** The cells the reader is on: `col..endCol` of one row of one sheet. */
export interface SheetSpeechTarget {
  sheetIndex: number;
  row: number;
  col: number;
  endCol: number;
  isHeader: boolean;
}

export interface SheetSpeechState {
  /** the bar is shown (reading, paused, or a notice is on display) */
  visible: boolean;
  phase: SpeechPhase;
  notice: SpeechNotice;
  scope: SheetSpeechScope;
  /** 0-based index of the unit being read */
  index: number;
  count: number;
  text: string;
  target: SheetSpeechTarget | null;
  rate: number;
  keepOnSelect: boolean;
}

export interface SheetSpeechSessionDeps {
  engine: SessionEngine;
  /** the units of `scope` as the sheet holds them right now */
  collect(scope: SheetSpeechScope): readonly SheetSpeechUnitInfo[];
  onState(state: SheetSpeechState): void;
  /** what is being read right now (null: nothing) */
  onHighlight(target: SheetSpeechTarget | null): void;
  initial?: { rate?: number; scope?: SheetSpeechScope; keepOnSelect?: boolean };
}

export interface SheetSpeechSession {
  getState(): SheetSpeechState;
  /** Read from the first unit of `scope` (default: the scope in use). False when nothing was started (unsupported / empty). */
  start(scope?: SheetSpeechScope): boolean;
  /** playing -> paused, paused -> playing (re-reads the current unit), idle with the bar open -> start. */
  togglePause(): void;
  /** Stop and hide the bar. */
  stop(): void;
  /** One unit on / back (stays paused when paused). False at the ends. */
  next(): boolean;
  prev(): boolean;
  setRate(rate: number): void;
  /** Changes what is read; while the bar is up the reading restarts from the first unit of the new scope. */
  setScope(scope: SheetSpeechScope): void;
  setKeepOnSelect(keep: boolean): void;
  onSelectionChanged(): void;
  /** `unchanged`: the units re-collected after an edit equal the ones being read. */
  onContentChanged(unchanged: boolean): void;
  onWorkbookReplaced(): void;
  destroy(): void;
}

const isReadable = (unit: SheetSpeechUnitInfo): boolean => typeof unit.text === 'string' && unit.text.trim() !== '';

export function targetOf(unit: SheetSpeechUnitInfo): SheetSpeechTarget {
  return { sheetIndex: unit.sheetIndex, row: unit.row, col: unit.col, endCol: unit.endCol, isHeader: unit.isHeader };
}

/** Same sentences about the same cells: what "the content being read did not change" means. */
export function sameSpeechUnits(a: readonly SheetSpeechUnitInfo[], b: readonly SheetSpeechUnitInfo[]): boolean {
  if (a.length !== b.length) return false;
  return a.every((unit, i) => {
    const other = b[i];
    return unit.text === other.text && unit.sheetIndex === other.sheetIndex && unit.row === other.row && unit.col === other.col && unit.endCol === other.endCol;
  });
}

export function createSheetSpeechSession(deps: SheetSpeechSessionDeps): SheetSpeechSession {
  let state: SheetSpeechState = {
    visible: false, phase: 'idle', notice: null, scope: deps.initial?.scope ?? 'selection', index: 0, count: 0, text: '', target: null,
    rate: clampRate(deps.initial?.rate ?? 1), keepOnSelect: deps.initial?.keepOnSelect ?? false,
  };
  let units: readonly SheetSpeechUnitInfo[] = [];
  let token = 0;
  let destroyed = false;

  const set = (patch: Partial<SheetSpeechState>): void => {
    state = { ...state, ...patch };
    deps.onState({ ...state });
  };
  const halt = (): void => {
    token += 1;
    try { deps.engine.cancel(); } catch { /* an engine that cannot cancel is already silent */ }
  };
  const clearHighlight = (): void => deps.onHighlight(null);

  const load = (scope: SheetSpeechScope): void => {
    try {
      units = deps.collect(scope).filter(isReadable);
    } catch {
      units = [];
    }
    set({ scope, index: 0, count: units.length, text: '', target: null });
  };

  /** Show the unit at `index` (text + highlight) without speaking it. */
  const show = (): SheetSpeechUnitInfo | null => {
    const unit = units[state.index];
    if (!unit) return null;
    const target = targetOf(unit);
    set({ text: unit.text, target });
    deps.onHighlight(target);
    return unit;
  };

  const finish = (notice: SpeechNotice): void => {
    halt();
    clearHighlight();
    set({ phase: 'idle', notice, text: '', target: null, index: 0 });
  };

  const speakCurrent = (): void => {
    const mine = ++token;
    const unit = show();
    if (!unit) { finish('done'); return; }
    set({ phase: 'playing', notice: null });
    const handlers = {
      onEnd: () => { if (mine === token && !destroyed) advance(); },
      onError: () => { if (mine === token && !destroyed) finish('failed'); },
    };
    try {
      deps.engine.speak(unit.text, { rate: state.rate }, handlers);
    } catch {
      if (mine === token) finish('failed');
    }
  };

  function advance(): void {
    if (state.index + 1 < units.length) {
      set({ index: state.index + 1 });
      speakCurrent();
    } else {
      finish('done');
    }
  }

  /** Load `scope`; read it, or park on its first unit when `paused`. Nothing to read shows a notice. */
  const open = (scope: SheetSpeechScope, paused: boolean): void => {
    halt();
    load(scope);
    if (units.length === 0) {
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

  const start = (scope: SheetSpeechScope = state.scope): boolean => {
    if (destroyed) return false;
    if (!deps.engine.available) {
      halt();
      clearHighlight();
      set({ visible: true, phase: 'idle', notice: 'unsupported', scope, index: 0, count: 0, text: '', target: null });
      return false;
    }
    open(scope, false);
    return units.length > 0;
  };

  const stop = (): void => {
    if (destroyed) return;
    halt();
    clearHighlight();
    units = [];
    set({ visible: false, phase: 'idle', notice: null, text: '', target: null, index: 0, count: 0 });
  };

  const move = (delta: 1 | -1): boolean => {
    const target = state.index + delta;
    if (destroyed || !state.visible || state.phase === 'idle' || target < 0 || target >= units.length) return false;
    halt();
    set({ index: target });
    if (state.phase === 'paused') show();
    else speakCurrent();
    return true;
  };

  /** Something the reading depends on changed: stop, but never touch a bar that only shows a notice. */
  const stopIfReading = (): void => {
    if (!destroyed && state.visible && state.phase !== 'idle') stop();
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
    next: () => move(1),
    prev: () => move(-1),
    setRate(rate) {
      set({ rate: clampRate(rate) });
      if (state.phase === 'playing') { halt(); speakCurrent(); }
    },
    setScope(scope) {
      if (destroyed) return;
      if (!state.visible) {
        set({ scope });
        return;
      }
      if (!deps.engine.available) {
        set({ scope });
        return;
      }
      open(scope, state.phase === 'paused');
    },
    setKeepOnSelect(keep) {
      set({ keepOnSelect: keep });
    },
    onSelectionChanged() {
      if (!state.keepOnSelect) stopIfReading();
    },
    onContentChanged(unchanged) {
      if (!unchanged) stopIfReading();
    },
    onWorkbookReplaced() {
      if (!destroyed && state.visible) stop();
    },
    destroy() {
      if (destroyed) return;
      halt();
      clearHighlight();
      destroyed = true;
    },
  };
}
