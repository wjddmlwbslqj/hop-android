import { normalizeRange, type RangeCoord } from './cell-ref';
import {
  cellRange,
  rangesIntersect,
  sameRange,
  toAccessor,
  unionRange,
  isSingleCell,
  type GridAccessor,
  type SheetLike,
} from './ranges-core';

export * from './ranges-core';

/** Region detection, used range, title trimming and visibility helpers (see ranges-core for the accessor). */

export type RegionKind = 'selection' | 'region' | 'used' | 'cell';

export interface RegionResult {
  range: RangeCoord;
  /** true when the probe budget ran out and the region may be smaller than the real one. */
  capped: boolean;
}

export interface RegionOptions {
  /** Upper bound of cell probes during region growth (large/sparse sheet guard). */
  maxProbes?: number;
}

export interface TrimmedTable {
  range: RangeCoord;
  /** Display text of each dropped title row (first non-empty cell), in order. */
  titles: string[];
  droppedRows: number;
}

const DEFAULT_MAX_PROBES = 2_000_000;
const MERGE_CONTENT_PROBE_CAP = 4096;
const MAX_TITLE_ROWS = 3;

/** A merge counts as content when any of its cells holds something (bounded probe). */
function isOccupiedMerge(g: GridAccessor, m: RangeCoord): boolean {
  let probes = 0;
  for (let r = m.startRow; r <= m.endRow; r += 1) {
    for (let c = m.startCol; c <= m.endCol; c += 1) {
      if (g.hasContent(r, c)) return true;
      probes += 1;
      if (probes >= MERGE_CONTENT_PROBE_CAP) return false;
    }
  }
  return false;
}

function occupiedMerges(g: GridAccessor): RangeCoord[] {
  return (g.merges ?? []).filter((m) => isOccupiedMerge(g, m));
}

/**
 * Bounding box of all content (merges that carry content grow it). Null for an empty grid.
 */
export function getUsedRange(src: SheetLike): RangeCoord | null {
  const g = toAccessor(src);
  if (!g.usedBounds) return null;
  return occupiedMerges(g).reduce((acc, m) => unionRange(acc, m), g.usedBounds);
}

function findSeed(g: GridAccessor, merges: readonly RangeCoord[], row: number, col: number): RangeCoord | null {
  const at = (r: number, c: number): RangeCoord | null => {
    if (r < 0 || c < 0) return null;
    const merge = merges.find((m) => r >= m.startRow && r <= m.endRow && c >= m.startCol && c <= m.endCol);
    if (merge) return merge;
    return g.hasContent(r, c) ? cellRange(r, c) : null;
  };
  const own = at(row, col);
  if (own) return own;
  // Empty seed: borrow the nearest populated neighbour (left, up, right, down, then diagonals).
  const order: Array<[number, number]> = [
    [0, -1], [-1, 0], [0, 1], [1, 0], [-1, -1], [-1, 1], [1, -1], [1, 1],
  ];
  for (const [dr, dc] of order) {
    const hit = at(row + dr, col + dc);
    if (hit) return hit;
  }
  return null;
}

function scanRing(g: GridAccessor, rect: RangeCoord, limit: RangeCoord, budget: { left: number }): RangeCoord {
  let next = rect;
  const r0 = Math.max(limit.startRow, rect.startRow - 1);
  const r1 = Math.min(limit.endRow, rect.endRow + 1);
  const c0 = Math.max(limit.startCol, rect.startCol - 1);
  const c1 = Math.min(limit.endCol, rect.endCol + 1);
  const probe = (r: number, c: number) => {
    budget.left -= 1;
    if (g.hasContent(r, c)) next = unionRange(next, cellRange(r, c));
  };
  if (rect.startRow - 1 >= limit.startRow) for (let c = c0; c <= c1 && budget.left > 0; c += 1) probe(rect.startRow - 1, c);
  if (rect.endRow + 1 <= limit.endRow) for (let c = c0; c <= c1 && budget.left > 0; c += 1) probe(rect.endRow + 1, c);
  if (rect.startCol - 1 >= limit.startCol) for (let r = r0; r <= r1 && budget.left > 0; r += 1) probe(r, rect.startCol - 1);
  if (rect.endCol + 1 <= limit.endCol) for (let r = r0; r <= r1 && budget.left > 0; r += 1) probe(r, rect.endCol + 1);
  return next;
}

/**
 * Excel "current region" (Ctrl+A / Ctrl+*): the smallest rectangle around the cell that is
 * enclosed by blank rows and blank columns (diagonal contact counts as connected). Hidden rows
 * and columns do not terminate or alter the region. An empty seed borrows its nearest populated
 * neighbour; a seed with no populated neighbour yields null.
 */
export function detectCurrentRegionDetailed(
  src: SheetLike,
  row: number,
  col: number,
  opts: RegionOptions = {},
): RegionResult | null {
  const g = toAccessor(src);
  if (!g.usedBounds) return null;
  const merges = occupiedMerges(g);
  const seed = findSeed(g, merges, row, col);
  if (!seed) return null;
  const limit = merges.reduce((acc, m) => unionRange(acc, m), g.usedBounds);
  const budget = { left: opts.maxProbes ?? DEFAULT_MAX_PROBES };
  let rect = seed;
  for (;;) {
    let next = scanRing(g, rect, limit, budget);
    const reach: RangeCoord = {
      startRow: next.startRow - 1, startCol: next.startCol - 1, endRow: next.endRow + 1, endCol: next.endCol + 1,
    };
    for (const m of merges) if (rangesIntersect(m, reach)) next = unionRange(next, m);
    if (sameRange(next, rect)) return { range: rect, capped: false };
    rect = next;
    if (budget.left <= 0) return { range: rect, capped: true };
  }
}

export function detectCurrentRegion(src: SheetLike, row: number, col: number, opts?: RegionOptions): RangeCoord | null {
  return detectCurrentRegionDetailed(src, row, col, opts)?.range ?? null;
}

/** Same as {@link detectCurrentRegion} for a `{ row, col }` cell object (e.g. the active cell). */
export function detectCurrentRegionAt(src: SheetLike, cell: { row: number; col: number }, opts?: RegionOptions): RangeCoord | null {
  return detectCurrentRegion(src, cell.row, cell.col, opts);
}

/**
 * Multi-cell selection -> unchanged. Single cell (or one merge) -> its current region, else the
 * used range of the sheet, else the cell itself.
 */
export function expandToRegionDetailed(
  src: SheetLike,
  range: RangeCoord,
  opts?: RegionOptions,
): { range: RangeCoord; kind: RegionKind; capped: boolean } {
  const g = toAccessor(src);
  const n = normalizeRange({ row: range.startRow, col: range.startCol }, { row: range.endRow, col: range.endCol });
  if (!isSingleCell(n, g.merges)) return { range: n, kind: 'selection', capped: false };
  const region = detectCurrentRegionDetailed(g, n.startRow, n.startCol, opts);
  if (region) return { range: region.range, kind: 'region', capped: region.capped };
  const used = getUsedRange(g);
  if (used) return { range: used, kind: 'used', capped: false };
  return { range: cellRange(n.startRow, n.startCol), kind: 'cell', capped: false };
}

export function expandToRegion(src: SheetLike, range: RangeCoord, opts?: RegionOptions): RangeCoord {
  return expandToRegionDetailed(src, range, opts).range;
}

function rowStats(g: GridAccessor, range: RangeCoord, row: number): { filled: number; numeric: number; first: number } {
  let filled = 0;
  let numeric = 0;
  let first = -1;
  for (let c = range.startCol; c <= range.endCol; c += 1) {
    if (!g.hasContent(row, c)) continue;
    filled += 1;
    if (first < 0) first = c;
    if (g.isNumericAt?.(row, c)) numeric += 1;
  }
  return { filled, numeric, first };
}

function spansMultipleCols(g: GridAccessor, row: number, col: number): boolean {
  return (g.merges ?? []).some((m) => m.startRow === row && m.startCol === col && m.endCol > m.startCol);
}

/**
 * Number of leading rows that form a title block: text-only rows with a single filled cell
 * followed by a row with two or more filled cells (the header or first data row).
 */
function countTitleRows(g: GridAccessor, range: RangeCoord): number {
  if (range.endCol === range.startCol) return 0;
  let titles = 0;
  let merged = false;
  while (titles < MAX_TITLE_ROWS && range.startRow + titles <= range.endRow) {
    const stats = rowStats(g, range, range.startRow + titles);
    if (stats.filled !== 1 || stats.numeric > 0) break;
    merged = merged || spansMultipleCols(g, range.startRow + titles, stats.first);
    titles += 1;
  }
  const headRow = range.startRow + titles;
  if (titles === 0 || range.endRow - headRow < 1) return 0;
  const head = rowStats(g, range, headRow);
  if (head.filled < 2) return 0;
  // A header with one label followed by data ("Item | | / A | 1") is not a title.
  return merged || head.numeric === 0 ? titles : 0;
}

/**
 * Drops leading title rows (see {@link countTitleRows}). Never leaves fewer than two rows and
 * drops at most three rows; a taller single-cell block is assumed to be data.
 */
export function trimTitleRows(src: SheetLike, range: RangeCoord): TrimmedTable {
  const g = toAccessor(src);
  const norm = normalizeRange({ row: range.startRow, col: range.startCol }, { row: range.endRow, col: range.endCol });
  const count = countTitleRows(g, norm);
  const titles: string[] = [];
  for (let i = 0; i < count; i += 1) {
    const first = rowStats(g, norm, norm.startRow + i).first;
    titles.push(g.textAt?.(norm.startRow + i, first) ?? '');
  }
  return { range: { ...norm, startRow: norm.startRow + count }, titles, droppedRows: count };
}

export function limitRange(
  range: RangeCoord,
  maxRows: number,
  maxCols: number,
): { range: RangeCoord; droppedRows: number; droppedCols: number } {
  const rows = range.endRow - range.startRow + 1;
  const cols = range.endCol - range.startCol + 1;
  const keepRows = Math.max(1, Math.min(rows, Math.floor(maxRows)));
  const keepCols = Math.max(1, Math.min(cols, Math.floor(maxCols)));
  return {
    range: { ...range, endRow: range.startRow + keepRows - 1, endCol: range.startCol + keepCols - 1 },
    droppedRows: rows - keepRows,
    droppedCols: cols - keepCols,
  };
}

/** Row indexes inside the range that are not hidden (filter or zero height), ascending. */
export function visibleRowsInRange(src: SheetLike, range: RangeCoord): number[] {
  const g = toAccessor(src);
  const out: number[] = [];
  for (let r = range.startRow; r <= range.endRow; r += 1) if (!g.isRowHidden?.(r)) out.push(r);
  return out;
}

export function visibleColsInRange(src: SheetLike, range: RangeCoord): number[] {
  const g = toAccessor(src);
  const out: number[] = [];
  for (let c = range.startCol; c <= range.endCol; c += 1) if (!g.isColHidden?.(c)) out.push(c);
  return out;
}
