/** Table mode body: size setup phase, then the sheet editor; result = VISIBLE text snapshot. */
import { t } from '../../hop-i18n';
import { SIDE_EDITOR_MAX_COLS, SIDE_EDITOR_MAX_ROWS } from '../engine/size-caps';
import type { TableSnapshot } from '../transfer/types';
import { isCompactViewport, type BodyContext, type SessionBody } from './body';
import type { Bounds, EditorLimits } from './editor-math';
import { SheetEditorState } from './editor-state';
import { SheetEditorView } from './editor-view';
import type { ShellHeaderState } from './shell';
import { createTableSetup, type TableSetupHandle, type TableSetupValues } from './table-setup';
import {
  createTableWorkbook,
  DEFAULT_TABLE_PALETTE,
  isTableSnapshotLike,
  tableSnapshotFromWorkbook,
  workbookFromTableSnapshot,
  type TableWorkbookLabels,
} from './table-workbook';
import type { SideSheetData, SideSheetResult, TableModeOptions, TablePalette } from './types';

const DEFAULT_LIMITS: EditorLimits = { maxRows: SIDE_EDITOR_MAX_ROWS, maxCols: SIDE_EDITOR_MAX_COLS };
const DEFAULT_SETUP: TableSetupValues = { rows: 4, cols: 3, headerRow: true, totalRow: false };

export interface TableBodyOptions {
  ctx: BodyContext;
  table: TableModeOptions;
  initial?: TableSnapshot;
  focus?: { row: number; col: number };
  /** Already translated subtitle of the setup phase. */
  setupSubtitle: string;
}

function limitsFor(base: EditorLimits, snapshot: TableSnapshot | undefined): EditorLimits {
  if (!snapshot) return base;
  return { maxRows: Math.max(base.maxRows, snapshot.rows), maxCols: Math.max(base.maxCols, snapshot.cols) };
}

export class TableBody implements SessionBody {
  readonly element: HTMLElement;
  private readonly ctx: BodyContext;
  private readonly palette: TablePalette;
  private readonly baseLimits: EditorLimits;
  private readonly state: SheetEditorState;
  private readonly view: SheetEditorView;
  private readonly setup: TableSetupHandle;
  private readonly labels: TableWorkbookLabels = { sheetName: t('hop.tableSheet.title'), total: t('hop.tableSheet.totalLabel') };
  private phase: 'setup' | 'editor';
  private headerRow: boolean;
  private startedFromSetup: boolean;
  private everStarted = false;
  private pendingFocus: { row: number; col: number } | undefined;

  constructor(options: TableBodyOptions) {
    const { ctx, table } = options;
    this.ctx = ctx;
    this.palette = table.palette ?? DEFAULT_TABLE_PALETTE;
    this.baseLimits = table.limits ?? DEFAULT_LIMITS;
    const defaults = table.defaults ?? DEFAULT_SETUP;
    this.phase = options.initial ? 'editor' : (table.start ?? 'setup');
    this.startedFromSetup = !options.initial;
    this.headerRow = options.initial ? Boolean(table.headerRow) : defaults.headerRow;
    this.pendingFocus = options.focus;

    const first = options.initial
      ? workbookFromTableSnapshot(options.initial, this.labels)
      : { workbook: createTableWorkbook(defaults.rows, defaults.cols, this.buildOptions(defaults)), bounds: { rows: defaults.rows, cols: defaults.cols } };
    this.state = new SheetEditorState(first.workbook, first.bounds, limitsFor(this.baseLimits, options.initial));
    this.view = new SheetEditorView({
      idPrefix: ctx.idPrefix,
      state: this.state,
      features: { ...ctx.features },
      colors: { bg: this.palette.headerBg.toLowerCase(), fg: '#111827' },
      cardsFirstDataRow: () => (this.headerRow ? 1 : 0),
      onChange: () => ctx.onHeaderChange(),
      onNotice: (text) => ctx.notify(text),
    });
    this.setup = createTableSetup({
      idPrefix: ctx.idPrefix,
      values: { ...defaults },
      limits: this.state.limits,
      showTotalRow: ctx.features.totalRow,
      showQuickBlank: ctx.features.quickBlank,
      subtitle: options.setupSubtitle,
      onChange: () => ctx.onHeaderChange(),
      onStart: () => this.startEditor(),
      onQuickBlank: () => ctx.applyResult(this.blankResult()),
    });
    this.element = document.createElement('div');
    this.element.className = 'hop-ts-table-body';
    this.element.append(this.setup.element, this.view.element);
    this.showPhase();
  }

  private buildOptions(values: TableSetupValues) {
    return { headerRow: values.headerRow, totalRow: values.totalRow, palette: this.palette, labels: this.labels };
  }

  private showPhase(): void {
    this.setup.element.hidden = this.phase !== 'setup';
    this.view.element.hidden = this.phase !== 'editor';
  }

  /** Compact screens get the keypad, wide tables on phones open as cards (3-3). */
  private applyViewDefaults(): void {
    const compact = isCompactViewport();
    const cards = this.ctx.features.cards && compact && this.state.bounds.cols >= 5;
    this.view.setCards(cards);
    this.view.setKeypad(compact);
  }

  private focusPending(): void {
    if (this.pendingFocus) {
      const pos = this.pendingFocus;
      this.pendingFocus = undefined;
      this.state.select(pos, pos);
    }
    this.view.refresh(true);
    this.view.focus();
  }

  mounted(): void {
    if (this.phase !== 'editor') return;
    this.applyViewDefaults();
    this.focusPending();
  }

  private startEditor(): void {
    const values = this.setup.getValues();
    const workbook = createTableWorkbook(values.rows, values.cols, this.buildOptions(values));
    const bounds: Bounds = { rows: values.rows, cols: values.cols };
    if (this.everStarted) this.state.replaceContent(workbook, bounds);
    else this.state.reset(workbook, bounds, this.baseLimits);
    this.everStarted = true;
    this.headerRow = values.headerRow;
    this.startedFromSetup = true;
    this.phase = 'editor';
    this.showPhase();
    this.applyViewDefaults();
    this.focusPending();
    this.ctx.onHeaderChange();
  }

  back(): void {
    this.view.flushEdit();
    this.setup.setValues({ ...this.setup.getValues(), rows: this.state.bounds.rows, cols: this.state.bounds.cols });
    this.phase = 'setup';
    this.showPhase();
    this.ctx.onHeaderChange();
  }

  private blankResult(): SideSheetResult {
    const values = this.setup.getValues();
    const workbook = createTableWorkbook(values.rows, values.cols, this.buildOptions(values));
    const snapshot = tableSnapshotFromWorkbook(workbook, { rows: values.rows, cols: values.cols });
    return { kind: 'table', snapshot, headerRow: values.headerRow };
  }

  header(): ShellHeaderState {
    if (this.phase === 'setup') {
      const v = this.setup.getValues();
      return { phase: 'setup', badge: `${v.rows} × ${v.cols}`, showBack: false, showApply: false, applyEnabled: false };
    }
    const { rows, cols } = this.state.bounds;
    return { phase: 'editor', badge: `${rows} × ${cols}`, showBack: this.startedFromSetup, showApply: true, applyEnabled: true };
  }

  getResult(): SideSheetResult {
    if (this.phase === 'setup') return this.blankResult();
    this.view.flushEdit();
    return { kind: 'table', snapshot: tableSnapshotFromWorkbook(this.state.workbook, this.state.bounds), headerRow: this.headerRow };
  }

  setInitialData(data: SideSheetData, opts?: { focus?: { row: number; col: number } }): void {
    if (!isTableSnapshotLike(data)) throw new TypeError('table side sheet expects a TableSnapshot');
    const loaded = workbookFromTableSnapshot(data, this.labels);
    this.view.setCards(false);
    this.state.reset(loaded.workbook, loaded.bounds, limitsFor(this.baseLimits, data));
    this.phase = 'editor';
    this.startedFromSetup = false;
    this.pendingFocus = opts?.focus;
    this.showPhase();
    this.applyViewDefaults();
    this.focusPending();
    this.ctx.onHeaderChange();
  }

  blockedReason(): string | null {
    return null;
  }

  focus(): void {
    if (this.phase === 'editor') this.view.focus();
  }

  setCards(open: boolean): void {
    this.view.setCards(open);
  }

  isCards(): boolean {
    return this.view.isCardsView();
  }

  destroy(): void {
    this.view.destroy();
    this.element.remove();
  }
}
