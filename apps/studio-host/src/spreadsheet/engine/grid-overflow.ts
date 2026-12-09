import type { RangeCoord } from './cell-ref';
import { GRID_MAX_COLS, GRID_MAX_ROWS } from './size-caps';

/**
 * Content the grid cannot show because it lies past `GRID_MAX_ROWS` / `GRID_MAX_COLS`. The cells are
 * still in the workbook (they are saved, exported and printed); the UI must say so instead of letting
 * the grid pretend the sheet ends there.
 */
export interface GridOverflow {
  /** Rows of content past the last reachable row (0 when none). */
  rows: number;
  /** Columns of content past the last reachable column (0 when none). */
  cols: number;
  /** Last row / column holding content, 1-based (what the user would call "the sheet has N rows"). */
  usedRows: number;
  usedCols: number;
}

/** `used` is the bounding box of the sheet's content (see `getUsedRange`), or null for an empty sheet. */
export function gridOverflow(
  used: RangeCoord | null,
  caps: { rows: number; cols: number } = { rows: GRID_MAX_ROWS, cols: GRID_MAX_COLS },
): GridOverflow | null {
  if (!used) return null;
  const usedRows = used.endRow + 1;
  const usedCols = used.endCol + 1;
  const rows = Math.max(0, usedRows - caps.rows);
  const cols = Math.max(0, usedCols - caps.cols);
  return rows === 0 && cols === 0 ? null : { rows, cols, usedRows, usedCols };
}

/** Stable text of an overflow (or ''), to announce a change once instead of on every repaint. */
export function overflowSignature(overflow: GridOverflow | null): string {
  return overflow ? `${overflow.usedRows}x${overflow.usedCols}` : '';
}
