/**
 * Table mode content: building the starting workbook (blank table with header / SUM total row, or a table loaded
 * from an existing snapshot as plain values) and turning the edited workbook back into a `TableSnapshot` of
 * VISIBLE text. Also the converter to the legacy `SheetTableSnapshot` that the Hangul/Word insert path consumes.
 */
import { recalculateWorkbook } from '../engine/calc-engine';
import { colIndexToName } from '../engine/cell-ref';
import { formatCellValue, parseUserInput } from '../engine/number-format';
import {
  cellKey,
  createEmptySheet,
  createWorkbook,
  type CellData,
  type CellStyle,
  type Workbook,
  type Worksheet,
} from '../engine/workbook-model';
import { TABLE_HEADER_STYLE } from '../../core/hop-brand-colors';
import type { SheetTableCellSnapshot, SheetTableSnapshot } from '../table-insert';
import { snapshotRangeForTransfer } from '../transfer/table-transfer';
import type { TableSnapshot, TransferCell } from '../transfer/types';
import type { Bounds } from './editor-math';
import type { TablePalette } from './types';

/** Look of the Hangul/Word table builder: the shared HOP table header style (`core/hop-brand-colors.ts`). */
export const DEFAULT_TABLE_PALETTE: TablePalette = {
  headerBg: TABLE_HEADER_STYLE.bg,
  headerText: TABLE_HEADER_STYLE.text,
  totalBg: '#F1F5F9',
};

export interface TableWorkbookLabels {
  sheetName: string;
  total: string;
}

export interface TableBuildOptions {
  headerRow: boolean;
  totalRow: boolean;
  palette?: TablePalette;
  labels: TableWorkbookLabels;
}

export function defaultColumnWidth(cols: number): number {
  return cols <= 3 ? 105 : cols <= 5 ? 92 : 80;
}

/** A text cell exactly as typed: never turns into a formula; numbers keep the text they were displayed with. */
export function plainTextCell(text: string, style?: CellStyle): CellData {
  const withStyle = style && Object.keys(style).length > 0 ? { style } : {};
  if (text === '') return { raw: '', value: null, ...withStyle };
  if (text.startsWith('=') || text.startsWith("'")) return { raw: `'${text}`, value: text, ...withStyle };
  const parsed = parseUserInput(text);
  const numeric = typeof parsed.value === 'number';
  if (numeric && formatCellValue(parsed.value, parsed.inferredNumFmt).text === text) {
    const merged: CellStyle = { ...(style ?? {}), ...(parsed.inferredNumFmt ? { numFmt: parsed.inferredNumFmt } : {}) };
    return { raw: text, value: parsed.value, ...(Object.keys(merged).length > 0 ? { style: merged } : {}) };
  }
  return { raw: text, value: text, ...withStyle };
}

function headerCellStyle(palette: TablePalette): CellStyle {
  return { bold: true, bg: palette.headerBg, color: palette.headerText, hAlign: 'center' };
}

function bodyCellStyle(row: number, palette: TablePalette): CellStyle | undefined {
  const bg = row % 2 === 0 && palette.stripeBg ? palette.stripeBg : palette.bodyBg;
  const style: CellStyle = {};
  if (bg) style.bg = bg;
  if (palette.bodyText) style.color = palette.bodyText;
  return Object.keys(style).length > 0 ? style : undefined;
}

function applyTotalRow(sheet: Worksheet, rows: number, cols: number, opts: TableBuildOptions, palette: TablePalette): void {
  const rTotal = rows - 1;
  const startRow1 = opts.headerRow && rows >= 3 ? 2 : 1;
  const endRow1 = Math.max(startRow1, rTotal);
  const totalStyle: CellStyle = { bold: true, bg: palette.totalBg };
  sheet.cells[cellKey(rTotal, 0)] = { raw: opts.labels.total, value: opts.labels.total, style: totalStyle };
  for (let c = 1; c < cols; c += 1) {
    const colName = colIndexToName(c);
    sheet.cells[cellKey(rTotal, c)] = {
      raw: `=SUM(${colName}${startRow1}:${colName}${endRow1})`,
      value: null,
      style: { ...totalStyle, hAlign: 'right' },
    };
  }
}

/** Blank table workbook (formerly `createInitialTableWorkbook`). */
export function createTableWorkbook(rows: number, cols: number, opts: TableBuildOptions): Workbook {
  const palette = opts.palette ?? DEFAULT_TABLE_PALETTE;
  const sheet = createEmptySheet(opts.labels.sheetName, 'table-sheet');
  sheet.showGridlines = true;
  for (let c = 0; c < cols; c += 1) sheet.colWidths[c] = defaultColumnWidth(cols);
  for (let r = opts.headerRow ? 1 : 0; r < rows; r += 1) {
    const style = bodyCellStyle(r, palette);
    if (!style) continue;
    for (let c = 0; c < cols; c += 1) sheet.cells[cellKey(r, c)] = { raw: '', value: null, style: { ...style } };
  }
  if (opts.headerRow) {
    for (let c = 0; c < cols; c += 1) sheet.cells[cellKey(0, c)] = { raw: '', value: null, style: headerCellStyle(palette) };
  }
  if (opts.totalRow && rows >= 2) applyTotalRow(sheet, rows, cols, opts, palette);
  const wb = createWorkbook('table-builder.xlsx', [sheet]);
  recalculateWorkbook(wb);
  return wb;
}

function styleOfTransferCell(cell: TransferCell): CellStyle {
  const style: CellStyle = {};
  if (cell.bold) style.bold = true;
  if (cell.italic) style.italic = true;
  if (cell.underline) style.underline = true;
  if (cell.strike) style.strikethrough = true;
  if (cell.color) style.color = cell.color;
  if (cell.bg) style.bg = cell.bg;
  if (cell.align) style.hAlign = cell.align;
  return style;
}

/** Existing table -> workbook. Texts become plain values (D1: formulas are not persisted in slide tables). */
export function workbookFromTableSnapshot(
  snapshot: TableSnapshot,
  labels: TableWorkbookLabels,
  opts: { maxCellChars?: number } = {},
): { workbook: Workbook; bounds: Bounds } {
  const rows = Math.max(1, snapshot.rows);
  const cols = Math.max(1, snapshot.cols);
  const sheet = createEmptySheet(labels.sheetName, 'table-sheet');
  sheet.showGridlines = true;
  const maxChars = opts.maxCellChars ?? 5000;
  for (let c = 0; c < cols; c += 1) {
    const width = snapshot.colWidthsPx?.[c];
    sheet.colWidths[c] = typeof width === 'number' && Number.isFinite(width) ? Math.max(40, Math.min(400, Math.round(width))) : defaultColumnWidth(cols);
  }
  for (let r = 0; r < rows; r += 1) {
    for (let c = 0; c < cols; c += 1) {
      const cell = snapshot.cells[r]?.[c];
      if (!cell) continue;
      const text = typeof cell.text === 'string' ? cell.text.slice(0, maxChars) : '';
      const data = plainTextCell(text, styleOfTransferCell(cell));
      if (data.raw !== '' || data.style) sheet.cells[cellKey(r, c)] = data;
    }
  }
  for (const merge of snapshot.merges ?? []) {
    if (merge.endRow > merge.startRow || merge.endCol > merge.startCol) sheet.merges.push({ ...merge });
  }
  const workbook = createWorkbook('table-builder.xlsx', [sheet]);
  recalculateWorkbook(workbook);
  return { workbook, bounds: { rows, cols } };
}

/** The edited workbook as VISIBLE text + styles of the cells inside `bounds` (blank rows/columns are kept). */
export function tableSnapshotFromWorkbook(workbook: Workbook, bounds: Bounds): TableSnapshot {
  recalculateWorkbook(workbook);
  return snapshotRangeForTransfer(
    workbook,
    { startRow: 0, startCol: 0, endRow: bounds.rows - 1, endCol: bounds.cols - 1 },
    {
      sheetIndex: 0,
      maxRows: bounds.rows,
      maxCols: bounds.cols,
      skipHidden: false,
      conditionalColors: false,
      trimTrailingBlank: false,
    },
  );
}

function legacyCell(cell: TransferCell, header: boolean): SheetTableCellSnapshot {
  return {
    text: cell.text,
    bold: cell.bold,
    italic: cell.italic,
    underline: cell.underline,
    strikethrough: cell.strike,
    color: cell.color,
    bg: cell.bg,
    hAlign: cell.align,
    fontSizePt: undefined,
    ...(header ? { isHeader: true } : {}),
  };
}

/** Result -> the snapshot shape of `insertSheetTableIntoDocument` (Hangul/Word document tables). */
export function tableSnapshotToSheetTable(snapshot: TableSnapshot, headerRow: boolean): SheetTableSnapshot {
  return {
    rows: snapshot.rows,
    cols: snapshot.cols,
    cells: snapshot.cells.map((line, r) => line.map((cell) => legacyCell(cell, headerRow && r === 0))),
    merges: (snapshot.merges ?? []).map((m) => ({ ...m })),
  };
}

/** Runtime guard for `setInitialData` (callers may pass anything). */
export function isTableSnapshotLike(value: unknown): value is TableSnapshot {
  const v = value as Partial<TableSnapshot> | null;
  return Boolean(v) && typeof v?.rows === 'number' && typeof v?.cols === 'number' && Array.isArray(v?.cells);
}
