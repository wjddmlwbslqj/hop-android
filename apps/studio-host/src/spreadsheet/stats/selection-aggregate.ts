import { formatRangeRef, normalizeRange, type RangeCoord } from '../engine/cell-ref';
import type { Worksheet } from '../engine/workbook-model';
import type { SheetStatsIndex } from './sheet-stats-index';

export interface SelectionAggregate {
  /** Non-empty cells (errors count here only). */
  count: number;
  numericCount: number;
  sum: number;
  /** null when the selection holds no numbers. */
  avg: number | null;
  min: number | null;
  max: number | null;
  /** A1-style address of the (content-clamped) range that was measured. */
  address: string;
  /** Rows hidden by a filter inside the selection (excluded, like the status bar of desktop spreadsheets). */
  hiddenRows: number;
}

interface Totals {
  count: number;
  numeric: number;
  sum: number;
  min: number | null;
  max: number | null;
}

/**
 * Selections smaller than `size / PROBE_FACTOR` are read cell by cell (a keyed lookup costs roughly
 * that many times more than one step of the flat loop); everything else walks the flat index once.
 */
const PROBE_FACTOR = 32;

const round12 = (value: number): number => Number(value.toPrecision(12));

export function normalizedSelection(range: RangeCoord): RangeCoord {
  return normalizeRange({ row: range.startRow, col: range.startCol }, { row: range.endRow, col: range.endCol });
}

export function emptyAggregate(range: RangeCoord): SelectionAggregate {
  const label = formatRangeRef(range.startRow, range.startCol, range.endRow, range.endCol);
  return { count: 0, numericCount: 0, sum: 0, avg: null, min: null, max: null, address: label, hiddenRows: 0 };
}

function clampToUsed(norm: RangeCoord, used: RangeCoord): RangeCoord {
  return {
    startRow: norm.startRow,
    startCol: norm.startCol,
    endRow: Math.max(norm.startRow, Math.min(norm.endRow, used.endRow)),
    endCol: Math.max(norm.startCol, Math.min(norm.endCol, used.endCol)),
  };
}

function hiddenInside(index: SheetStatsIndex, range: RangeCoord): number {
  let hidden = 0;
  for (const row of index.hiddenSorted) {
    if (row > range.endRow) break;
    if (row >= range.startRow) hidden += 1;
  }
  return hidden;
}

function take(totals: Totals, value: number): void {
  totals.numeric += 1;
  totals.sum += value;
  if (totals.min === null || value < totals.min) totals.min = value;
  if (totals.max === null || value > totals.max) totals.max = value;
}

function scanFlat(index: SheetStatsIndex, r: RangeCoord): Totals {
  const totals: Totals = { count: 0, numeric: 0, sum: 0, min: null, max: null };
  const { rows, cols, kinds, nums, hiddenRows } = index;
  const checkHidden = hiddenRows.size > 0;
  for (let i = 0; i < index.size; i += 1) {
    const row = rows[i];
    if (row < r.startRow || row > r.endRow) continue;
    const col = cols[i];
    if (col < r.startCol || col > r.endCol) continue;
    if (checkHidden && hiddenRows.has(row)) continue;
    totals.count += 1;
    if (kinds[i] === 2) take(totals, nums[i]);
  }
  return totals;
}

function scanProbe(sheet: Worksheet, index: SheetStatsIndex, r: RangeCoord): Totals {
  const totals: Totals = { count: 0, numeric: 0, sum: 0, min: null, max: null };
  for (let row = r.startRow; row <= r.endRow; row += 1) {
    if (index.hiddenRows.has(row)) continue;
    for (let col = r.startCol; col <= r.endCol; col += 1) {
      const value = sheet.cells[`${row}:${col}`]?.value;
      if (value === undefined || value === null || value === '') continue;
      totals.count += 1;
      if (typeof value === 'number' && Number.isFinite(value)) take(totals, value);
    }
  }
  return totals;
}

/**
 * Count / sum / average / min / max of a selection from a prepared {@link SheetStatsIndex}. Filter-hidden
 * (and zero-height) rows are excluded; the range is clamped to the sheet's content, so "select all" on a
 * 1M-row sheet costs the same as selecting the used area.
 */
export function aggregateSelection(sheet: Worksheet, index: SheetStatsIndex, range: RangeCoord): SelectionAggregate {
  const norm = normalizedSelection(range);
  if (!index.used) return emptyAggregate(norm);
  const clamped = clampToUsed(norm, index.used);
  const area = (clamped.endRow - clamped.startRow + 1) * (clamped.endCol - clamped.startCol + 1);
  const totals = area * PROBE_FACTOR <= index.size ? scanProbe(sheet, index, clamped) : scanFlat(index, clamped);
  return {
    count: totals.count,
    numericCount: totals.numeric,
    sum: round12(totals.sum),
    avg: totals.numeric > 0 ? round12(totals.sum / totals.numeric) : null,
    min: totals.min,
    max: totals.max,
    address: formatRangeRef(clamped.startRow, clamped.startCol, clamped.endRow, clamped.endCol),
    hiddenRows: hiddenInside(index, clamped),
  };
}
