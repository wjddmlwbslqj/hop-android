import { t } from '../../hop-i18n';
import { sortRange } from '../engine/data-ops';
import { resolveDataRegion } from '../engine/data-region';
import { deleteColsAt, deleteRowsAt, insertColsAt, insertRowsAt } from '../engine/structure-edit';
import { createSampleWorkbook, type SampleWorkbookId } from '../engine/sample-workbooks';
import {
  cellKey,
  clearRange,
  getCell,
  mergeRange,
  setCellStyle,
  unmergeRange,
  type CellStyle,
  type ChartType,
} from '../engine/workbook-model';
import { rangeToRef, suggestChartRange } from '../transfer/chart-transfer';
import { createClipboardActions, type ClipboardActions } from './sheet-clipboard-actions';
import type { EditActions } from './sheet-edit-actions';
import type { SheetHostContext } from './sheet-host-context';

export type FreezeMode = 'topRow' | 'firstCol' | 'selection' | 'none';
export type ConditionalKind = 'colorScale' | 'dataBar' | 'clear';
export type StyleToggle = 'bold' | 'italic' | 'underline' | 'strikethrough' | 'wrap';

export interface DataActions {
  /** Clipboard of the grid (keyboard shortcuts and native copy/cut/paste events use it too). */
  clipboard: ClipboardActions;
  copy(): void;
  cut(): void;
  paste(): void;
  toggleStyle(prop: StyleToggle): void;
  setStyle(patch: Partial<CellStyle>): void;
  applyAllBorders(): void;
  toggleMerge(): void;
  clear(mode: 'all' | 'contents' | 'formats'): void;
  insertChart(type: ChartType): void;
  insertRow(): void;
  deleteRow(): void;
  insertCol(): void;
  deleteCol(): void;
  editNote(): void;
  insertFunction(fnName: string): void;
  toggleShowFormulas(): void;
  sort(asc: boolean): void;
  toggleFilter(): void;
  applyConditional(kind: ConditionalKind): void;
  freeze(mode: FreezeMode): void;
  toggleGridlines(): void;
  loadSample(id: SampleWorkbookId): void;
}

const BORDER = { style: 'thin', color: '#334155' } as const;
let chartSerial = 0;

function newChartId(): string {
  chartSerial += 1;
  return `chart-${Date.now()}-${chartSerial}`;
}

export function createDataActions(ctx: SheetHostContext, edit: EditActions): DataActions {
  const { state } = ctx;
  const clipboard = createClipboardActions(ctx);

  const mutate = (fn: () => void) => {
    ctx.commitHistory();
    fn();
    ctx.sync(false);
  };

  return {
    clipboard,
    copy: () => clipboard.copy(),
    cut: () => clipboard.cut(),
    paste: () => clipboard.paste(),
    toggleStyle(prop) {
      const current = Boolean(getCell(ctx.sheet(), state.active.row, state.active.col)?.style?.[prop]);
      edit.applyToSelection((s, r, c) => setCellStyle(s, r, c, { [prop]: !current }));
    },
    setStyle: (patch) => edit.applyToSelection((s, r, c) => setCellStyle(s, r, c, patch)),
    applyAllBorders: () =>
      edit.applyToSelection((s, r, c) =>
        setCellStyle(s, r, c, { borders: { top: BORDER, right: BORDER, bottom: BORDER, left: BORDER } }),
      ),
    toggleMerge() {
      mutate(() => {
        const rng = ctx.currentRange();
        if (rng.startRow === rng.endRow && rng.startCol === rng.endCol) unmergeRange(ctx.sheet(), rng);
        else mergeRange(ctx.sheet(), rng);
      });
    },
    clear: (mode) => mutate(() => clearRange(ctx.sheet(), ctx.currentRange(), mode)),
    insertChart(type) {
      const sheet = ctx.sheet();
      const range = suggestChartRange(sheet, ctx.currentRange());
      if (!range) {
        ctx.toast(t('hop.sheetSend.chartNoData'));
        return;
      }
      const dataRange = rangeToRef(range);
      const id = newChartId();
      ctx.commitHistory();
      sheet.charts.push({
        id,
        type,
        title: `${sheet.name} (${dataRange})`,
        dataRange,
        x: 60 + sheet.charts.length * 24,
        y: 160 + sheet.charts.length * 24,
        width: 400,
        height: 220,
      });
      state.selectedChartId = id;
      state.chartKind = type;
      ctx.sync(false);
    },
    insertRow: () => mutate(() => insertRowsAt(state.workbook, state.workbook.activeSheetIndex, state.active.row, 1)),
    deleteRow: () => mutate(() => deleteRowsAt(state.workbook, state.workbook.activeSheetIndex, state.active.row, 1)),
    insertCol: () => mutate(() => insertColsAt(state.workbook, state.workbook.activeSheetIndex, state.active.col, 1)),
    deleteCol: () => mutate(() => deleteColsAt(state.workbook, state.workbook.activeSheetIndex, state.active.col, 1)),
    editNote() {
      const existing = getCell(ctx.sheet(), state.active.row, state.active.col)?.note ?? '';
      const next = window.prompt(t('hop.sheet.notePrompt'), existing);
      if (next === null) return;
      mutate(() => {
        const key = cellKey(state.active.row, state.active.col);
        const cell = ctx.sheet().cells[key] ?? { raw: '', value: null };
        if (next.trim()) cell.note = next.trim();
        else delete cell.note;
        ctx.sheet().cells[key] = cell;
      });
    },
    insertFunction(fnName) {
      state.editing = true;
      state.editText = `=${fnName}(`;
      ctx.sync(false);
      ctx.parts.formulaBar?.focusInput();
    },
    toggleShowFormulas() {
      state.showFormulas = !state.showFormulas;
      ctx.sync(false);
    },
    sort(asc) {
      mutate(() => sortRange(ctx.sheet(), resolveDataRegion(ctx.sheet(), ctx.currentRange()), state.active.col, asc, true));
    },
    toggleFilter() {
      mutate(() => {
        const sheet = ctx.sheet();
        sheet.filter = sheet.filter ? undefined : { range: resolveDataRegion(sheet, ctx.currentRange()), columns: {} };
      });
    },
    applyConditional(kind) {
      mutate(() => {
        const sheet = ctx.sheet();
        if (kind === 'clear') sheet.conditionalRules = [];
        else sheet.conditionalRules.push({ id: `cf-${Date.now()}`, kind, range: ctx.currentRange() });
      });
    },
    freeze(mode) {
      mutate(() => {
        const sheet = ctx.sheet();
        if (mode === 'none') sheet.freeze = undefined;
        else if (mode === 'topRow') sheet.freeze = { row: 1, col: 0 };
        else if (mode === 'firstCol') sheet.freeze = { row: 0, col: 1 };
        else sheet.freeze = { row: state.active.row, col: state.active.col };
      });
    },
    toggleGridlines() {
      ctx.touch();
      ctx.sheet().showGridlines = !ctx.sheet().showGridlines;
      ctx.sync(false);
    },
    loadSample(id) {
      ctx.loadWorkbook(createSampleWorkbook(id, ctx.lang()));
      ctx.sync(true);
    },
  };
}
