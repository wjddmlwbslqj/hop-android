/**
 * Read aloud for the sheet workspace: composes the pure session, the shared speech engine, the bar and the grid
 * highlight. Reads the selected rows (a single cell reads its table) or the whole sheet as "header value" sentences,
 * one row at a time. It never edits the workbook and never moves the user's cursor: the row being read is a
 * highlight + a scroll, not a selection.
 *
 *  - stops when the selection changes (unless "keep reading" is on: a fixed range keeps going), when what is being
 *    read is edited, when the workbook is replaced and when the workspace is hidden / destroyed;
 *  - the engine is created on first use and probes `speechSynthesis` / the Android bridge at that moment (native
 *    Android TTS goes through the same engine); without either the bar says so instead of pretending to read;
 *  - speed, range, voice and "keep reading" are remembered (localStorage, failures ignored).
 */
import { getLocale } from '../../hop-i18n';
import { browserSpeechEnvironment, type SpeechEnvironment } from '../../host/bridges/speech-engine';
import {
  createSheetSpeechSession, sameSpeechUnits,
  type SheetSpeechSession, type SheetSpeechState, type SheetSpeechTarget,
} from '../speech/sheet-speech-session';
import { loadSheetSpeechPrefs, saveSheetSpeechPrefs, type PrefsStorageLike, type SheetSpeechPrefs } from '../speech/sheet-speech-prefs';
import type { SheetSpeechScope, SheetSpeechSelection, SheetSpeechUnitInfo } from '../speech/sheet-speech-source';
import { createSheetSpeechBar, type SheetSpeechBar, type SheetSpeechBarActions } from './sheet-speech-bar';
import { createLazySpeechEngine } from './sheet-speech-engine';

export interface SheetReaderDeps {
  /** the units of `scope` for `selection` (the cell range a reading started on stays fixed while it runs) */
  collect(scope: SheetSpeechScope, selection: SheetSpeechSelection): SheetSpeechUnitInfo[];
  /** where the cursor is now (sheet + normalized range) */
  currentSelection(): SheetSpeechSelection;
  /** the highlight moved: repaint the grid and bring the row into view (target null: nothing is highlighted) */
  reveal(target: SheetSpeechTarget | null): void;
  /** the reading state changed (the bar was already repainted) */
  onState?(state: SheetSpeechState): void;
  /** test seams */
  storage?: PrefsStorageLike | null;
  environment?: () => SpeechEnvironment;
  locale?: () => string;
}

export interface SheetReader {
  /** put the bar into the workspace, right before `before` (the sheet tabs) */
  mount(parent: HTMLElement, before: HTMLElement): void;
  /** read `scope` (default: the remembered one); false when nothing could be started (the bar then shows why) */
  start(scope?: SheetSpeechScope): boolean;
  stop(): void;
  /** true while a sentence is being spoken (not while paused or idle) */
  isReading(): boolean;
  getState(): SheetSpeechState;
  getTarget(): SheetSpeechTarget | null;
  /** a sheet event happened: `selection` the cursor / sheet may have moved, `edit` content may have changed, `load` the workbook was replaced */
  onSheetEvent(kind: 'selection' | 'edit' | 'load'): void;
  destroy(): void;
}

function defaultStorage(): PrefsStorageLike | null {
  try {
    return globalThis.localStorage ?? null;
  } catch {
    return null;
  }
}

const selectionSignature = (s: SheetSpeechSelection): string =>
  `${s.sheetIndex}:${s.range.startRow},${s.range.startCol},${s.range.endRow},${s.range.endCol}`;

/** The bar's buttons and options: they drive the session and remember what the user chose. */
function barActions(
  session: () => SheetSpeechSession,
  remember: (patch: Partial<SheetSpeechPrefs>) => void,
  setVoice: (name: string | null) => void,
): SheetSpeechBarActions {
  return {
    prev: () => { session().prev(); },
    next: () => { session().next(); },
    toggle: () => session().togglePause(),
    stop: () => session().stop(),
    setRate: (rate) => {
      session().setRate(rate);
      remember({ rate: session().getState().rate });
    },
    setScope: (scope) => {
      session().setScope(scope);
      remember({ scope });
    },
    setKeepOnSelect: (keep) => {
      session().setKeepOnSelect(keep);
      remember({ keepOnSelect: keep });
    },
    setVoice: (name) => {
      remember({ voiceName: name });
      setVoice(name);
    },
  };
}

export function createSheetReader(deps: SheetReaderDeps): SheetReader {
  const storage = deps.storage === undefined ? defaultStorage() : deps.storage;
  let prefs: SheetSpeechPrefs = loadSheetSpeechPrefs(storage);
  let session: SheetSpeechSession | null = null;
  let bar: SheetSpeechBar | null = null;
  /** the selection and the units of the reading in progress (what "content changed" is measured against) */
  let readingSelection: SheetSpeechSelection | null = null;
  let readingUnits: SheetSpeechUnitInfo[] = [];
  let lastSelectionSig = '';
  let target: SheetSpeechTarget | null = null;

  const engine = createLazySpeechEngine({
    environment: deps.environment ?? browserSpeechEnvironment,
    locale: deps.locale ?? getLocale,
    voiceName: () => prefs.voiceName,
    onVoices: (voices) => bar?.setVoices(voices, prefs.voiceName),
  });

  const remember = (patch: Partial<SheetSpeechPrefs>) => {
    prefs = { ...prefs, ...patch };
    saveSheetSpeechPrefs(storage, prefs);
  };

  const collect = (scope: SheetSpeechScope): SheetSpeechUnitInfo[] => {
    readingSelection = deps.currentSelection();
    lastSelectionSig = selectionSignature(readingSelection);
    readingUnits = deps.collect(scope, readingSelection);
    return readingUnits;
  };

  const getSession = (): SheetSpeechSession => {
    session ??= createSheetSpeechSession({
      engine: engine.session,
      collect,
      onState: (state) => {
        bar?.render(state);
        deps.onState?.(state);
      },
      onHighlight: (next) => {
        target = next;
        deps.reveal(next);
      },
      initial: { rate: prefs.rate, scope: prefs.scope, keepOnSelect: prefs.keepOnSelect },
    });
    return session;
  };

  /** An edit happened: the reading goes on only if the rows it reads are exactly what they were. */
  const recheckContent = () => {
    if (!session || !readingSelection) return;
    const state = session.getState();
    if (!state.visible || state.phase === 'idle') return;
    let now: SheetSpeechUnitInfo[];
    try {
      now = deps.collect(state.scope, readingSelection);
    } catch {
      now = [];
    }
    session.onContentChanged(sameSpeechUnits(readingUnits, now));
  };

  return {
    mount(parent, before) {
      bar = createSheetSpeechBar(barActions(getSession, remember, engine.setVoice));
      parent.insertBefore(bar.element, before);
      bar.render(getSession().getState());
    },
    start(scope) {
      const started = getSession().start(scope ?? prefs.scope);
      if (scope) remember({ scope });
      return started;
    },
    stop() {
      session?.stop();
    },
    isReading: () => session?.getState().phase === 'playing',
    getState: () => getSession().getState(),
    getTarget: () => target,
    onSheetEvent(kind) {
      if (!session) return;
      if (kind === 'load') {
        session.onWorkbookReplaced();
        return;
      }
      const signature = selectionSignature(deps.currentSelection());
      if (signature !== lastSelectionSig) {
        lastSelectionSig = signature;
        session.onSelectionChanged();
      }
      if (kind === 'edit') recheckContent();
    },
    destroy() {
      session?.destroy();
      engine.destroy();
      bar?.destroy();
      session = null;
      bar = null;
      target = null;
    },
  };
}
