import { normalizeRange, parseCellRef, type RangeCoord } from './cell-ref';
import { colNameToIndex } from './col-names';
import { MAX_SHEET_COL, MAX_SHEET_ROW } from './formula-refs';
import type { AstNode } from './formula-parser';
import { RANGE_EXACT_CELLS, RANGE_MAX_CELLS } from './size-caps';

/** A formula reference resolved to a sheet and the range it names (whole columns / rows span the full sheet). */
export interface ResolvedRef {
  sheetIdx: number;
  range: RangeCoord;
  /** `A:A` / `1:1` style: its values are bounded to what the sheet really uses. */
  whole: boolean;
}

export type SheetFinder = (name: string | undefined, fallbackIdx: number) => number;

const COLUMN = /^\$?([A-Za-z]{1,3})$/;
const ROW = /^\$?([1-9]\d{0,6})$/;

function wholeColumns(start: string, end: string): RangeCoord | null {
  const a = COLUMN.exec(start);
  const b = COLUMN.exec(end);
  if (!a || !b) return null;
  const [ca, cb] = [colNameToIndex(a[1]), colNameToIndex(b[1])];
  if (ca < 0 || cb < 0 || Math.max(ca, cb) > MAX_SHEET_COL) return null;
  return { startRow: 0, endRow: MAX_SHEET_ROW, startCol: Math.min(ca, cb), endCol: Math.max(ca, cb) };
}

function wholeRows(start: string, end: string): RangeCoord | null {
  const a = ROW.exec(start);
  const b = ROW.exec(end);
  if (!a || !b) return null;
  const [ra, rb] = [Number(a[1]) - 1, Number(b[1]) - 1];
  if (Math.max(ra, rb) > MAX_SHEET_ROW) return null;
  return { startRow: Math.min(ra, rb), endRow: Math.max(ra, rb), startCol: 0, endCol: MAX_SHEET_COL };
}

/** The reference node (`ref` or `range`) as sheet + range; null for anything that is not a valid reference. */
export function resolveReferenceNode(node: AstNode, sheetIdx: number, findSheet: SheetFinder): ResolvedRef | null {
  if (node.kind !== 'ref' && node.kind !== 'range') return null;
  const idx = findSheet(node.sheet, sheetIdx);
  if (idx < 0) return null;
  if (node.kind === 'ref') {
    const coord = parseCellRef(node.ref);
    return coord
      ? { sheetIdx: idx, whole: false, range: { startRow: coord.row, startCol: coord.col, endRow: coord.row, endCol: coord.col } }
      : null;
  }
  const left = parseCellRef(node.start);
  const right = parseCellRef(node.end);
  if (left && right) return { sheetIdx: idx, whole: false, range: normalizeRange(left, right) };
  const whole = wholeColumns(node.start, node.end) ?? wholeRows(node.start, node.end);
  return whole ? { sheetIdx: idx, whole: true, range: whole } : null;
}

export interface UsedEnd {
  endRow: number;
  endCol: number;
}

const cells = (range: RangeCoord): number => (range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1);

/**
 * The part of a reference whose cells are read. A range of up to {@link RANGE_EXACT_CELLS} cells is
 * read exactly; a whole column / row or a larger range is cut to the end of the sheet's used area
 * (cells beyond it are empty by definition, so sums, counts and lookups are unchanged). Null when
 * even that is more than {@link RANGE_MAX_CELLS}: the formula then reports #VALUE!, never a
 * partial result.
 */
export function readableRange(ref: ResolvedRef, used: UsedEnd | null): RangeCoord | null {
  const full = ref.range;
  const exact = !ref.whole && cells(full) <= RANGE_EXACT_CELLS;
  const range = exact
    ? full
    : {
        ...full,
        endRow: Math.max(full.startRow, Math.min(full.endRow, used?.endRow ?? full.startRow)),
        endCol: Math.max(full.startCol, Math.min(full.endCol, used?.endCol ?? full.startCol)),
      };
  return cells(range) > RANGE_MAX_CELLS ? null : range;
}
