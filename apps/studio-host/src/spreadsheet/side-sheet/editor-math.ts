/** Pure helpers of the side sheet editor (DOM-free): positions, size clamps, AutoSum planning, key movement. */
import { formatRangeRef, type RangeCoord } from '../engine/cell-ref';
import { getCell, type Worksheet } from '../engine/workbook-model';

export interface Pos {
  row: number;
  col: number;
}

export interface Bounds {
  rows: number;
  cols: number;
}

export interface EditorLimits {
  maxRows: number;
  maxCols: number;
}

export function clampDim(value: number, max: number): number {
  if (!Number.isFinite(value)) return 1;
  return Math.max(1, Math.min(max, Math.trunc(value)));
}

export function isSingleCell(range: RangeCoord): boolean {
  return range.startRow === range.endRow && range.startCol === range.endCol;
}

/** Where AutoSum writes and which range it sums; null when the user has to type the range. */
export function computeAutoSum(
  sheet: Worksheet,
  range: RangeCoord,
  active: Pos,
  bounds: Bounds,
): { target: Pos; range: string } | null {
  if (isSingleCell(range)) {
    let above = active.row - 1;
    while (above >= 0 && typeof getCell(sheet, above, active.col)?.value === 'number') above -= 1;
    if (above < active.row - 1) return { target: active, range: formatRangeRef(above + 1, active.col, active.row - 1, active.col) };
    let left = active.col - 1;
    while (left >= 0 && typeof getCell(sheet, active.row, left)?.value === 'number') left -= 1;
    if (left < active.col - 1) return { target: active, range: formatRangeRef(active.row, left + 1, active.row, active.col - 1) };
    return null;
  }
  if (range.endRow + 1 >= bounds.rows) return null;
  const sum = formatRangeRef(range.startRow, range.startCol, range.endRow, range.endCol);
  return { target: { row: range.endRow + 1, col: range.startCol }, range: sum };
}

/** Arrow / Enter / Tab movement. `extend` keeps the anchor (Shift+Arrow). */
export function keyMovement(key: string, shift: boolean): { dr: number; dc: number; extend: boolean } | null {
  if (key === 'ArrowUp') return { dr: -1, dc: 0, extend: shift };
  if (key === 'ArrowDown') return { dr: 1, dc: 0, extend: shift };
  if (key === 'ArrowLeft') return { dr: 0, dc: -1, extend: shift };
  if (key === 'ArrowRight') return { dr: 0, dc: 1, extend: shift };
  if (key === 'Enter') return { dr: shift ? -1 : 1, dc: 0, extend: false };
  if (key === 'Tab') return { dr: 0, dc: shift ? -1 : 1, extend: false };
  return null;
}
