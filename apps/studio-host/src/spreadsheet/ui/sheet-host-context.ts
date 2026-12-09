import { showToast } from '@/upstream/ui';
import { workspaceTransferHub, type WorkspaceTransferHub } from '../../host/workspace-transfer';
import { getLocale } from '../../hop-i18n';
import { normalizeRange, type RangeCoord } from '../engine/cell-ref';
import { createSampleWorkbook } from '../engine/sample-workbooks';
import { WorkbookHistory, type ChartType, type Workbook, type Worksheet } from '../engine/workbook-model';
import type { FindBarController } from './sheet-find-bar';
import type { FormulaBarController } from './sheet-formula-bar';
import type { SheetGrid } from './sheet-grid';
import type { SheetCardsController } from './sheet-cards-controller';
import type { SheetInsights } from './sheet-insights';
import type { KeypadController } from './sheet-keypad';
import type { SheetRibbonController } from './sheet-ribbon';
import type { SheetStatusController } from './sheet-status-bar';
import type { SheetViewModesController } from './sheet-view-modes';
import type { SheetChangeKind, SheetChangeListener, SheetHostOptions, SheetSelectionInfo } from './sheet-host-types';

export interface CellPos {
  row: number;
  col: number;
}

/** All mutable state of the sheet host. Modules read it through the context; nothing caches it. */
export interface SheetHostState {
  /** REPLACED by undo/redo/open: always read `ctx.state.workbook`. */
  workbook: Workbook;
  active: CellPos;
  anchor: CellPos;
  editing: boolean;
  editText: string;
  showFormulas: boolean;
  cardsOpen: boolean;
  openCardRow: number | null;
  zoom: number;
  visible: boolean;
  selectedChartId: string | null;
  /** Chart kind used when "send chart" has to build a chart from a plain range. */
  chartKind: ChartType;
  /** View modes of this workspace only (see `sheet-view-modes.ts`). */
  darkMode: boolean;
  focusMode: boolean;
  /** Increments with every mutation; `savedVersion` is the version last opened / saved. */
  version: number;
  savedVersion: number;
  /** Change kind the next sync reports (set by `loadWorkbook`), instead of the default edit/selection. */
  pendingChange: SheetChangeKind | null;
}

export interface SheetHostParts {
  grid: SheetGrid;
  ribbon: SheetRibbonController;
  formulaBar: FormulaBarController;
  keypad: KeypadController;
  find: FindBarController;
  status: SheetStatusController;
  cards: SheetCardsController;
  viewModes: SheetViewModesController;
  insights: SheetInsights;
}

export interface ToastAction {
  label: string;
  onClick: () => void;
}

export interface SheetHostContext {
  options: SheetHostOptions;
  studioRoot: HTMLElement | null;
  root: HTMLElement;
  state: SheetHostState;
  history: WorkbookHistory;
  /** Assigned by the composition root once every part exists. */
  parts: Partial<SheetHostParts>;
  lang(): 'ko' | 'en';
  sheet(): Worksheet;
  currentRange(): RangeCoord;
  /** Snapshot BEFORE a mutation (undo point) and mark the workbook changed. */
  commitHistory(): void;
  /** Mark the workbook changed without an undo point (column width, filter choice ...). */
  touch(): void;
  /** Recalculate and repaint everything. Assigned by the composition root. */
  sync(scrollIntoView?: boolean): void;
  hub(): WorkspaceTransferHub;
  toast(message: string, action?: ToastAction): void;
  isDirty(): boolean;
  /** Marks the given version (default: the current one) as saved; a later edit keeps the workbook dirty. */
  markSaved(version?: number): void;
  /** Replace the workbook (open / sample): clean history, selection at A1, not dirty. */
  loadWorkbook(workbook: Workbook): void;
  emitChange(kind: SheetChangeKind): void;
  addListener(listener: SheetChangeListener): () => void;
}

/** The real selection (sheet, normalized range, cursor cell). */
export function selectionInfo(ctx: SheetHostContext): SheetSelectionInfo {
  return {
    sheetIndex: ctx.state.workbook.activeSheetIndex,
    range: ctx.currentRange(),
    active: { ...ctx.state.active },
  };
}

export function createSheetHostContext(options: SheetHostOptions, root: HTMLElement): SheetHostContext {
  const lang = (): 'ko' | 'en' => (getLocale() === 'en' ? 'en' : 'ko');
  const state: SheetHostState = {
    workbook: createSampleWorkbook('sales', lang()),
    active: { row: 0, col: 0 },
    anchor: { row: 0, col: 0 },
    editing: false,
    editText: '',
    showFormulas: false,
    cardsOpen: false,
    openCardRow: null,
    zoom: 1,
    visible: false,
    selectedChartId: null,
    chartKind: 'column',
    darkMode: false,
    focusMode: false,
    version: 0,
    savedVersion: 0,
    pendingChange: null,
  };
  const history = new WorkbookHistory(80);
  const listeners = new Set<SheetChangeListener>();

  const ctx: SheetHostContext = {
    options,
    studioRoot: options.studioRoot ?? document.getElementById('studio-root'),
    root,
    state,
    history,
    parts: {},
    lang,
    sheet: () => state.workbook.sheets[state.workbook.activeSheetIndex] ?? state.workbook.sheets[0],
    currentRange: () => normalizeRange(state.active, state.anchor),
    commitHistory() {
      history.push(state.workbook);
      state.version += 1;
    },
    touch() {
      state.version += 1;
    },
    sync: () => undefined,
    hub: () => options.hub ?? workspaceTransferHub,
    toast: (message, action) => showToast(action ? { message, action } : { message }),
    isDirty: () => state.version !== state.savedVersion,
    markSaved(version = state.version) {
      state.savedVersion = version;
      ctx.emitChange('save');
    },
    loadWorkbook(workbook) {
      state.workbook = workbook;
      history.clear();
      state.active = { row: 0, col: 0 };
      state.anchor = { row: 0, col: 0 };
      state.editing = false;
      state.editText = '';
      state.selectedChartId = null;
      state.openCardRow = null;
      state.version += 1;
      state.savedVersion = state.version;
      state.pendingChange = 'load';
      // A bar left open would keep matches/selection scope of the previous workbook.
      ctx.parts.find?.close();
    },
    emitChange(kind) {
      for (const listener of [...listeners]) {
        try {
          listener({ kind, dirty: ctx.isDirty() });
        } catch {
          // A faulty observer must not break editing.
        }
      }
    },
    addListener(listener) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
  };
  return ctx;
}
