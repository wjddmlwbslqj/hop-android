import { colIndexToName, colNameToIndex } from './col-names';

export { colIndexToName, colNameToIndex };
/** The one reference-shifting helper (copy, fill, sort and paste all use it); implemented in `formula-refs.ts`. */
export { shiftFormulaRefs } from './formula-refs';

export interface CellCoord {
  row: number;
  col: number;
  absRow: boolean;
  absCol: boolean;
}

export interface RangeCoord {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export function parseCellRef(ref: string): CellCoord | null {
  const match = /^\s*(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})\s*$/.exec(ref);
  if (!match) return null;
  const col = colNameToIndex(match[2]);
  const row = Number.parseInt(match[4], 10) - 1;
  if (col < 0 || row < 0 || row > 1048575) return null;
  return {
    row,
    col,
    absCol: match[1] === '$',
    absRow: match[3] === '$',
  };
}

export function formatCellRef(
  row: number,
  col: number,
  absRow = false,
  absCol = false,
): string {
  return `${absCol ? '$' : ''}${colIndexToName(col)}${absRow ? '$' : ''}${row + 1}`;
}

export function normalizeRange(a: { row: number; col: number }, b: { row: number; col: number }): RangeCoord {
  return {
    startRow: Math.min(a.row, b.row),
    startCol: Math.min(a.col, b.col),
    endRow: Math.max(a.row, b.row),
    endCol: Math.max(a.col, b.col),
  };
}

export function parseRangeRef(ref: string): RangeCoord | null {
  const parts = ref.split(':');
  if (parts.length === 1) {
    const single = parseCellRef(parts[0]);
    if (!single) return null;
    return {
      startRow: single.row,
      startCol: single.col,
      endRow: single.row,
      endCol: single.col,
    };
  }
  if (parts.length === 2) {
    const left = parseCellRef(parts[0]);
    const right = parseCellRef(parts[1]);
    if (!left || !right) return null;
    return normalizeRange(left, right);
  }
  return null;
}

export function formatRangeRef(r1: number, c1: number, r2: number, c2: number): string {
  const norm = normalizeRange({ row: r1, col: c1 }, { row: r2, col: c2 });
  if (norm.startRow === norm.endRow && norm.startCol === norm.endCol) {
    return formatCellRef(norm.startRow, norm.startCol);
  }
  return `${formatCellRef(norm.startRow, norm.startCol)}:${formatCellRef(norm.endRow, norm.endCol)}`;
}
