import type { RangeCoord } from './cell-ref';
import { normalizeRange } from './cell-ref';

export type CellErrorCode =
  | '#DIV/0!'
  | '#VALUE!'
  | '#REF!'
  | '#NAME?'
  | '#N/A'
  | '#NUM!'
  | '#CIRC!';

export interface CellError {
  error: CellErrorCode;
}

export type CellValue = null | number | string | boolean | CellError;

export function isCellError(val: unknown): val is CellError {
  return typeof val === 'object' && val !== null && typeof (val as CellError).error === 'string';
}

export interface CellBorderSide {
  style: 'thin' | 'medium' | 'double';
  color?: string;
}

export interface CellBorders {
  top?: CellBorderSide;
  right?: CellBorderSide;
  bottom?: CellBorderSide;
  left?: CellBorderSide;
}

export interface CellStyle {
  fontFamily?: string;
  fontSizePt?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  color?: string;
  bg?: string;
  hAlign?: 'left' | 'center' | 'right';
  vAlign?: 'top' | 'middle' | 'bottom';
  wrap?: boolean;
  numFmt?: string;
  borders?: CellBorders;
}

export interface CellData {
  raw: string;
  value: CellValue;
  style?: CellStyle;
  note?: string;
}

export type ChartType = 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut';

/**
 * Explicit series definition of a persisted chart: the cell formulas exactly as stored in the file
 * (`Sheet1!$B$2:$B$6`) plus the cached literal data. Only present on charts whose series cannot be
 * derived from `ChartSpec.dataRange` (see `engine/chart-source.ts`), e.g. charts imported from `.xlsx`
 * files that reference other sheets or non-adjacent columns.
 */
export interface ChartSeriesSource {
  name?: string;
  nameRef?: string;
  catRef?: string;
  valRef?: string;
  /** Cached/literal category labels (index-aligned with `values`). */
  categories?: string[];
  categoriesNumeric?: boolean;
  /** Cached/literal values; `null` = blank point. */
  values?: Array<number | null>;
  color?: string;
}

export interface ChartSpec {
  id: string;
  type: ChartType;
  title: string;
  /** Source range on the chart's own sheet (`A2:E6`). Series are derived from it (`engine/chart-source.ts`). */
  dataRange: string;
  /** Position/size in grid pixels (grid origin = top-left of the row/column headers). Persisted as a cell anchor in `.xlsx`. */
  x: number;
  y: number;
  width: number;
  height: number;
  /** Legend visibility; `undefined` = shown (sheet default). */
  showLegend?: boolean;
  /** Per-series colours (`#RRGGBB`) overriding the default palette; index = series index. */
  colors?: string[];
  /** Explicit series (imported charts that do not follow the `dataRange` layout). Wins over `dataRange`. */
  series?: ChartSeriesSource[];
}

export type ConditionalRule =
  | {
      id: string;
      kind: 'colorScale';
      range: RangeCoord;
      minColor?: string;
      midColor?: string;
      maxColor?: string;
    }
  | {
      id: string;
      kind: 'dataBar';
      range: RangeCoord;
      barColor?: string;
    }
  | {
      id: string;
      kind: 'gt' | 'lt' | 'eq' | 'contains';
      range: RangeCoord;
      operand: string;
      bg: string;
      color: string;
    }
  | {
      id: string;
      kind: 'duplicate';
      range: RangeCoord;
      bg: string;
      color: string;
    };

/**
 * One `<dataValidation>` of a worksheet, as stored in the file: its attributes (`sqref`, `type`, `operator`,
 * messages ...) and its formulas. HOP does not enforce it while typing; it is kept so that a foreign `.xlsx`
 * round-trips with the rules intact.
 */
export interface SheetValidation {
  attrs: Record<string, string>;
  formula1?: string;
  formula2?: string;
}

/** A defined name (named range, print area ...). `sheetId` is the `Worksheet.id` of a sheet-scoped name. */
export interface DefinedName {
  name: string;
  ref: string;
  sheetId?: string;
  hidden?: boolean;
}

/** What HOP knows about the file a workbook was opened from (set by the `.xlsx` reader only). */
export interface WorkbookSourceInfo {
  fileName: string;
  /** Content of the file that HOP cannot keep, grouped by kind (`io/xlsx-features.ts`). Empty = lossless. */
  dropped: Array<{ kind: string; count: number }>;
}

export interface FilterState {
  range: RangeCoord;
  /** Column index -> allowed display strings. Absence means all values allowed. */
  columns: Record<number, string[]>;
}

export interface FreezePane {
  row: number;
  col: number;
}

export interface Worksheet {
  id: string;
  name: string;
  cells: Record<string, CellData>;
  colWidths: Record<number, number>;
  rowHeights: Record<number, number>;
  merges: RangeCoord[];
  freeze?: FreezePane;
  charts: ChartSpec[];
  conditionalRules: ConditionalRule[];
  /** Data validation rules kept for the round trip (not enforced by the grid). */
  validations?: SheetValidation[];
  filter?: FilterState;
  showGridlines: boolean;
}

export interface Workbook {
  title: string;
  sheets: Worksheet[];
  activeSheetIndex: number;
  /** Defined names of a foreign `.xlsx`, written back unchanged so formulas that use them keep working in Excel. */
  definedNames?: DefinedName[];
  /** Set when the workbook was opened from a `.xlsx` file. */
  source?: WorkbookSourceInfo;
}

export const DEFAULT_COL_WIDTH = 96;
export const DEFAULT_ROW_HEIGHT = 26;
/** The caps live in one module; re-exported here so existing imports keep working. */
export { GRID_MAX_COLS, GRID_MAX_ROWS } from './size-caps';

export function cellKey(row: number, col: number): string {
  return `${row}:${col}`;
}

export function parseCellKey(key: string): { row: number; col: number } | null {
  const parts = key.split(':');
  if (parts.length !== 2) return null;
  const row = Number.parseInt(parts[0], 10);
  const col = Number.parseInt(parts[1], 10);
  if (!Number.isFinite(row) || !Number.isFinite(col) || row < 0 || col < 0) return null;
  return { row, col };
}

export function createEmptySheet(name = 'Sheet1', id?: string): Worksheet {
  return {
    id: id ?? `sheet-${Math.random().toString(36).slice(2, 8)}`,
    name,
    cells: {},
    colWidths: {},
    rowHeights: {},
    merges: [],
    charts: [],
    conditionalRules: [],
    showGridlines: true,
  };
}

export function createWorkbook(title = 'Workbook.xlsx', sheets?: Worksheet[]): Workbook {
  return {
    title,
    sheets: sheets && sheets.length > 0 ? sheets : [createEmptySheet('Sheet1', 'sheet-1')],
    activeSheetIndex: 0,
  };
}

export function cloneWorkbook(wb: Workbook): Workbook {
  return structuredClone(wb);
}

export function getCell(sheet: Worksheet, row: number, col: number): CellData | undefined {
  return sheet.cells[cellKey(row, col)];
}

export function setCellRaw(
  sheet: Worksheet,
  row: number,
  col: number,
  raw: string,
  evaluatedValue?: CellValue,
  numFmt?: string,
): CellData | undefined {
  const k = cellKey(row, col);
  const prev = sheet.cells[k];
  if (raw === '' && !prev?.style && !prev?.note) {
    delete sheet.cells[k];
    return undefined;
  }
  const style = numFmt
    ? { ...(prev?.style ?? {}), numFmt: prev?.style?.numFmt ?? numFmt }
    : prev?.style;
  const next: CellData = {
    raw,
    value: evaluatedValue !== undefined ? evaluatedValue : raw === '' ? null : raw,
    ...(style ? { style } : {}),
    ...(prev?.note ? { note: prev.note } : {}),
  };
  sheet.cells[k] = next;
  return next;
}

export function setCellStyle(sheet: Worksheet, row: number, col: number, patch: Partial<CellStyle>): void {
  const k = cellKey(row, col);
  const prev = sheet.cells[k] ?? { raw: '', value: null };
  const mergedStyle: CellStyle = {
    ...(prev.style ?? {}),
    ...patch,
    borders: patch.borders !== undefined ? patch.borders : prev.style?.borders,
  };
  sheet.cells[k] = {
    ...prev,
    style: mergedStyle,
  };
}

export function clearRange(sheet: Worksheet, range: RangeCoord, mode: 'all' | 'contents' | 'formats'): void {
  const norm = normalizeRange({ row: range.startRow, col: range.startCol }, { row: range.endRow, col: range.endCol });
  for (let r = norm.startRow; r <= norm.endRow; r += 1) {
    for (let c = norm.startCol; c <= norm.endCol; c += 1) {
      const k = cellKey(r, c);
      const cell = sheet.cells[k];
      if (!cell) continue;
      if (mode === 'all') {
        delete sheet.cells[k];
      } else if (mode === 'contents') {
        if (cell.style || cell.note) {
          sheet.cells[k] = { ...cell, raw: '', value: null };
        } else {
          delete sheet.cells[k];
        }
      } else if (cell.raw !== '' || cell.note) {
        const { style: _drop, ...rest } = cell;
        sheet.cells[k] = rest;
      } else {
        delete sheet.cells[k];
      }
    }
  }
}

export function findMergeAt(sheet: Worksheet, row: number, col: number): RangeCoord | null {
  for (const m of sheet.merges) {
    if (row >= m.startRow && row <= m.endRow && col >= m.startCol && col <= m.endCol) return m;
  }
  return null;
}

export function mergeRange(sheet: Worksheet, range: RangeCoord): boolean {
  const norm = normalizeRange({ row: range.startRow, col: range.startCol }, { row: range.endRow, col: range.endCol });
  if (norm.startRow === norm.endRow && norm.startCol === norm.endCol) return false;
  sheet.merges = sheet.merges.filter(
    (m) => m.endRow < norm.startRow || m.startRow > norm.endRow || m.endCol < norm.startCol || m.startCol > norm.endCol,
  );
  sheet.merges.push(norm);
  return true;
}

export function unmergeRange(sheet: Worksheet, range: RangeCoord): boolean {
  const before = sheet.merges.length;
  const norm = normalizeRange({ row: range.startRow, col: range.startCol }, { row: range.endRow, col: range.endCol });
  sheet.merges = sheet.merges.filter(
    (m) => m.endRow < norm.startRow || m.startRow > norm.endRow || m.endCol < norm.startCol || m.startCol > norm.endCol,
  );
  return sheet.merges.length !== before;
}

export function addSheet(wb: Workbook, requestedName?: string): Worksheet {
  let idx = wb.sheets.length + 1;
  let name = requestedName?.trim() || `Sheet${idx}`;
  const used = new Set(wb.sheets.map((s) => s.name.toLowerCase()));
  while (used.has(name.toLowerCase())) {
    idx += 1;
    name = `Sheet${idx}`;
  }
  const sheet = createEmptySheet(name);
  wb.sheets.push(sheet);
  wb.activeSheetIndex = wb.sheets.length - 1;
  return sheet;
}

export function serializeRangeToTsv(sheet: Worksheet, range: RangeCoord, displayFn: (c: CellData | undefined) => string): string {
  const norm = normalizeRange({ row: range.startRow, col: range.startCol }, { row: range.endRow, col: range.endCol });
  const rows: string[] = [];
  for (let r = norm.startRow; r <= norm.endRow; r += 1) {
    const cols: string[] = [];
    for (let c = norm.startCol; c <= norm.endCol; c += 1) {
      cols.push(displayFn(getCell(sheet, r, c)).replace(/[\t\r\n]/g, ' '));
    }
    rows.push(cols.join('\t'));
  }
  return rows.join('\n');
}

export function parseTsvClipboard(text: string): string[][] {
  return text
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    .replace(/\n$/, '')
    .split('\n')
    .map((line) => line.split('\t'));
}

export class WorkbookHistory {
  private undoStack: Workbook[] = [];
  private redoStack: Workbook[] = [];
  private readonly limit: number;

  constructor(limit = 80) {
    this.limit = limit;
  }

  push(snapshot: Workbook): void {
    this.undoStack.push(cloneWorkbook(snapshot));
    if (this.undoStack.length > this.limit) this.undoStack.shift();
    this.redoStack = [];
  }

  canUndo(): boolean {
    return this.undoStack.length > 0;
  }

  canRedo(): boolean {
    return this.redoStack.length > 0;
  }

  undo(current: Workbook): Workbook | null {
    const prev = this.undoStack.pop();
    if (!prev) return null;
    this.redoStack.push(cloneWorkbook(current));
    return prev;
  }

  redo(current: Workbook): Workbook | null {
    const next = this.redoStack.pop();
    if (!next) return null;
    this.undoStack.push(cloneWorkbook(current));
    return next;
  }

  clear(): void {
    this.undoStack = [];
    this.redoStack = [];
  }
}
