import { formatRangeRef, normalizeRange, type RangeCoord } from '../engine/cell-ref';
import { evaluateConditionalFormat } from '../engine/data-ops';
import {
  expandToRegionDetailed,
  getUsedRange,
  sheetAccessor,
  trimTitleRows,
  visibleColsInRange,
  visibleRowsInRange,
} from '../engine/ranges';
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  getCell,
  type Workbook,
  type Worksheet,
} from '../engine/workbook-model';
import { TRANSFER_MAX_COLS, TRANSFER_MAX_ROWS } from '../engine/size-caps';
import { buildSheetRangeSnapshot, type SheetTableCellSnapshot } from '../table-insert';
import { normalizeCssColor } from './colors';
import type { SheetTransferTable, TableSnapshot, TransferCell, TransferSelection } from './types';

export interface SnapshotOptions {
  /** Defaults to the workbook's active sheet. */
  sheetIndex?: number;
  /** Visible rows kept (default 200). */
  maxRows?: number;
  /** Visible columns kept (default 50). */
  maxCols?: number;
  /** Skip filter-hidden / zero-size rows and zero-width columns (default true). */
  skipHidden?: boolean;
  /** Overlay conditional-format background/text colors (default true; data bars are ignored). */
  conditionalColors?: boolean;
  /** Shorten texts longer than this many characters with an ellipsis (default 5000). */
  maxCellChars?: number;
  /** Cut trailing rows/columns that hold no content (default true). */
  trimTrailingBlank?: boolean;
}

export interface TableTransferOptions extends SnapshotOptions {
  /** A single cell expands to its surrounding table (default true). */
  autoExpand?: boolean;
  /** Drop title rows above an auto-expanded table (default true). */
  skipTitleRows?: boolean;
  /** Also drop title rows of an explicit multi-cell selection (default false). */
  trimExplicitSelection?: boolean;
}

export { TRANSFER_MAX_COLS, TRANSFER_MAX_ROWS };
const MAX_CELL_CHARS = 5000;

function emptySnapshot(): TableSnapshot {
  return { rows: 0, cols: 0, cells: [], truncated: { rows: 0, cols: 0, cells: 0 } };
}

function range(start: number, end: number): number[] {
  const out: number[] = [];
  for (let i = start; i <= end; i += 1) out.push(i);
  return out;
}

function takeFirst(list: number[], limit: number): { kept: number[]; dropped: number } {
  const keep = Math.max(1, Math.floor(limit));
  return { kept: list.slice(0, keep), dropped: Math.max(0, list.length - keep) };
}

/** Cuts trailing rows/cols that lie beyond the sheet's content, never moving the start. */
function clampToContent(sheet: Worksheet, norm: RangeCoord): RangeCoord {
  const used = getUsedRange(sheet);
  if (!used) return norm;
  return {
    ...norm,
    endRow: Math.max(norm.startRow, Math.min(norm.endRow, used.endRow)),
    endCol: Math.max(norm.startCol, Math.min(norm.endCol, used.endCol)),
  };
}

function shorten(text: string, max: number): string {
  if (text.length <= max) return text;
  const chars = [...text];
  return chars.length <= max ? text : `${chars.slice(0, Math.max(1, max - 1)).join('')}…`;
}

function toTransferCell(base: SheetTableCellSnapshot, text: string): TransferCell {
  const out: TransferCell = { text };
  if (base.bg) out.bg = base.bg;
  if (base.color) out.color = base.color;
  if (base.bold) out.bold = true;
  if (base.hAlign) out.align = base.hAlign;
  if (base.italic) out.italic = true;
  if (base.underline) out.underline = true;
  if (base.strikethrough) out.strike = true;
  return out;
}

function overlayConditional(sheet: Worksheet, row: number, col: number, cell: TransferCell): void {
  if (!getCell(sheet, row, col)) return;
  const cf = evaluateConditionalFormat(sheet, row, col);
  const bg = normalizeCssColor(cf.bg);
  const color = normalizeCssColor(cf.color);
  if (bg) cell.bg = bg;
  if (color) cell.color = color;
}

function indexSpan(kept: number[], start: number, end: number): [number, number] | null {
  let first = -1;
  let last = -1;
  kept.forEach((value, i) => {
    if (value < start || value > end) return;
    if (first < 0) first = i;
    last = i;
  });
  return first < 0 ? null : [first, last];
}

/** Re-bases sheet merges onto the kept (non-hidden, capped) rows and columns. */
function remapMerges(sheet: Worksheet, rows: number[], cols: number[]): RangeCoord[] {
  const out: RangeCoord[] = [];
  for (const m of sheet.merges) {
    const rs = indexSpan(rows, m.startRow, m.endRow);
    const cs = indexSpan(cols, m.startCol, m.endCol);
    if (!rs || !cs || (rs[0] === rs[1] && cs[0] === cs[1])) continue;
    out.push({ startRow: rs[0], endRow: rs[1], startCol: cs[0], endCol: cs[1] });
  }
  return out;
}

/**
 * Snapshot of a sheet range exactly as the grid shows it: formatted display text (dates,
 * currency, errors such as `#DIV/0!`), colors, bold, alignment. Hidden rows/columns are skipped,
 * blank cells stay in place, and caps are reported through `truncated`.
 */
export function snapshotRangeForTransfer(
  workbook: Workbook,
  selection: RangeCoord,
  opts: SnapshotOptions = {},
): TableSnapshot {
  const sheetIndex = opts.sheetIndex ?? workbook.activeSheetIndex;
  const sheet = workbook.sheets[sheetIndex];
  if (!sheet) return emptySnapshot();
  const accessor = sheetAccessor(sheet);
  const norm = normalizeRange({ row: selection.startRow, col: selection.startCol }, { row: selection.endRow, col: selection.endCol });
  const bounded = opts.trimTrailingBlank === false ? norm : clampToContent(sheet, norm);
  const skip = opts.skipHidden !== false;
  const allRows = skip ? visibleRowsInRange(accessor, bounded) : range(bounded.startRow, bounded.endRow);
  const allCols = skip ? visibleColsInRange(accessor, bounded) : range(bounded.startCol, bounded.endCol);
  const rowPick = takeFirst(allRows, opts.maxRows ?? TRANSFER_MAX_ROWS);
  const colPick = takeFirst(allCols, opts.maxCols ?? TRANSFER_MAX_COLS);
  if (rowPick.kept.length === 0 || colPick.kept.length === 0) return emptySnapshot();
  return assemble(workbook, sheetIndex, rowPick, colPick, opts);
}

function assemble(
  workbook: Workbook,
  sheetIndex: number,
  rowPick: { kept: number[]; dropped: number },
  colPick: { kept: number[]; dropped: number },
  opts: SnapshotOptions,
): TableSnapshot {
  const sheet = workbook.sheets[sheetIndex];
  const rows = rowPick.kept;
  const cols = colPick.kept;
  const box: RangeCoord = {
    startRow: rows[0], endRow: rows[rows.length - 1], startCol: cols[0], endCol: cols[cols.length - 1],
  };
  const raw = buildSheetRangeSnapshot(workbook, sheetIndex, box);
  const maxChars = opts.maxCellChars ?? MAX_CELL_CHARS;
  const withColors = opts.conditionalColors !== false && sheet.conditionalRules.length > 0;
  let shortened = 0;
  const cells = rows.map((r) =>
    cols.map((c) => {
      const base = raw.cells[r - box.startRow][c - box.startCol];
      const text = shorten(base.text, maxChars);
      if (text !== base.text) shortened += 1;
      const cell = toTransferCell(base, text);
      if (withColors) overlayConditional(sheet, r, c, cell);
      return cell;
    }),
  );
  return {
    rows: rows.length,
    cols: cols.length,
    cells,
    colWidthsPx: cols.map((c) => sheet.colWidths[c] ?? DEFAULT_COL_WIDTH),
    rowHeightsPx: rows.map((r) => sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT),
    sourceRows: rows,
    sourceCols: cols,
    merges: remapMerges(sheet, rows, cols),
    truncated: { rows: rowPick.dropped, cols: colPick.dropped, cells: shortened },
  };
}

function firstRowLooksLikeHeader(sheet: Worksheet, snapshot: TableSnapshot): boolean {
  const row = snapshot.sourceRows?.[0];
  if (row === undefined) return false;
  let filled = 0;
  for (const col of snapshot.sourceCols ?? []) {
    const value = getCell(sheet, row, col)?.value;
    if (typeof value === 'number') return false;
    if (value !== null && value !== undefined && value !== '') filled += 1;
  }
  return filled > 0;
}

function hasAnyText(snapshot: TableSnapshot): boolean {
  return snapshot.cells.some((line) => line.some((cell) => cell.text !== ''));
}

/**
 * What "send this to a slide / document" should carry. A single cell expands to its surrounding
 * table (blank rows/columns bound it) with title rows above the header dropped; a multi-cell
 * selection is used as selected. Returns null when nothing visible would be sent.
 */
export function getSheetTableForTransfer(
  workbook: Workbook,
  selection: TransferSelection,
  opts: TableTransferOptions = {},
): SheetTransferTable | null {
  const sheetIndex = selection.sheetIndex ?? workbook.activeSheetIndex;
  const sheet = workbook.sheets[sheetIndex];
  if (!sheet) return null;
  const accessor = sheetAccessor(sheet);
  const picked =
    opts.autoExpand === false
      ? { range: normalizeRange({ row: selection.range.startRow, col: selection.range.startCol }, { row: selection.range.endRow, col: selection.range.endCol }), kind: 'selection' as const }
      : expandToRegionDetailed(accessor, selection.range);
  const autoExpanded = picked.kind === 'region' || picked.kind === 'used';
  let source = picked.range;
  let titles: string[] = [];
  if (opts.skipTitleRows !== false && (autoExpanded || opts.trimExplicitSelection)) {
    const trimmed = trimTitleRows(accessor, source);
    source = trimmed.range;
    titles = trimmed.titles;
  }
  const snapshot = snapshotRangeForTransfer(workbook, source, { ...opts, sheetIndex });
  if (snapshot.rows === 0 || !hasAnyText(snapshot)) return null;
  const rows = snapshot.sourceRows ?? [];
  const cols = snapshot.sourceCols ?? [];
  const kept: RangeCoord = {
    startRow: rows[0], endRow: rows[rows.length - 1], startCol: cols[0], endCol: cols[cols.length - 1],
  };
  return {
    snapshot,
    sheetName: sheet.name,
    rangeLabel: formatRangeRef(kept.startRow, kept.startCol, kept.endRow, kept.endCol),
    range: kept,
    ...(titles[0] ? { title: titles[0] } : {}),
    titles,
    autoExpanded,
    hasHeaderRow: firstRowLooksLikeHeader(sheet, snapshot),
  };
}

/** Plain strings for consumers that only need text (first row = headers when `hasHeaderRow`). */
export function snapshotToStringRows(snapshot: TableSnapshot): string[][] {
  return snapshot.cells.map((line) => line.map((cell) => cell.text));
}
