import type { RangeCoord } from '../engine/cell-ref';
import { computeHiddenFilterRows } from '../engine/data-ops';
import { getUsedRange } from '../engine/ranges';
import type { GridAccessor } from '../engine/ranges-core';
import { isCellNonEmpty } from '../engine/ranges-core';
import type { Worksheet } from '../engine/workbook-model';

/**
 * A flat, read-only snapshot of one sheet that the status bar and the statistics popup aggregate
 * from. It is built with ONE pass over the sparse cell store and is then reused for every selection
 * change until the workbook revision changes (see `stats-cache.ts`), so moving the cursor never
 * rescans the sheet. Counting only needs the cells that hold a value, so those are kept in parallel
 * typed arrays; a selection is then a tight loop over them (a few ms for 250k cells) instead of a
 * string-keyed lookup per selected cell.
 */
export interface SheetStatsIndex {
  /** Number of counted entries (cells whose value is neither null nor ''). */
  readonly size: number;
  readonly rows: Int32Array;
  readonly cols: Int32Array;
  /** 1 = counted, not a finite number; 2 = counted finite number (its value is in `nums`). */
  readonly kinds: Uint8Array;
  readonly nums: Float64Array;
  /** Bounding box of all content including merges that hold content (null for an empty sheet). */
  readonly used: RangeCoord | null;
  /** Filter-hidden rows and rows with zero height; excluded from the selection numbers. */
  readonly hiddenRows: ReadonlySet<number>;
  /** The same rows, ascending (for counting the hidden ones inside a range without scanning rows). */
  readonly hiddenSorted: readonly number[];
}

/** `"12:3"` -> row 12 / col 3 without allocating (keys are digits, one colon). Returns false when malformed. */
function parseKeyInto(key: string, out: { row: number; col: number }): boolean {
  let value = 0;
  let digits = 0;
  let row = -1;
  for (let i = 0; i < key.length; i += 1) {
    const code = key.charCodeAt(i);
    if (code >= 48 && code <= 57) {
      value = value * 10 + (code - 48);
      digits += 1;
    } else if (code === 58 && row < 0 && digits > 0) {
      row = value;
      value = 0;
      digits = 0;
    } else {
      return false;
    }
  }
  if (row < 0 || digits === 0) return false;
  out.row = row;
  out.col = value;
  return true;
}

function hiddenRowsOf(sheet: Worksheet): { set: Set<number>; sorted: number[] } {
  const set = computeHiddenFilterRows(sheet);
  for (const [row, height] of Object.entries(sheet.rowHeights ?? {})) {
    if (height === 0) set.add(Number(row));
  }
  return { set, sorted: [...set].sort((a, b) => a - b) };
}

/** Content probe for merged areas (bounded by `getUsedRange`), straight on the sparse store. */
function contentProbe(sheet: Worksheet): Pick<GridAccessor, 'hasContent'> {
  return { hasContent: (r, c) => isCellNonEmpty(sheet.cells[`${r}:${c}`]) };
}

export function buildSheetStatsIndex(sheet: Worksheet): SheetStatsIndex {
  const keys = Object.keys(sheet.cells);
  const rows = new Int32Array(keys.length);
  const cols = new Int32Array(keys.length);
  const kinds = new Uint8Array(keys.length);
  const nums = new Float64Array(keys.length);
  const pos = { row: 0, col: 0 };
  let size = 0;
  let bounds: RangeCoord | null = null;
  for (const key of keys) {
    const cell = sheet.cells[key];
    if (!cell || !parseKeyInto(key, pos)) continue;
    if (isCellNonEmpty(cell)) {
      bounds = bounds
        ? {
            startRow: Math.min(bounds.startRow, pos.row),
            startCol: Math.min(bounds.startCol, pos.col),
            endRow: Math.max(bounds.endRow, pos.row),
            endCol: Math.max(bounds.endCol, pos.col),
          }
        : { startRow: pos.row, startCol: pos.col, endRow: pos.row, endCol: pos.col };
    }
    const value = cell.value;
    if (value === null || value === '') continue;
    rows[size] = pos.row;
    cols[size] = pos.col;
    if (typeof value === 'number' && Number.isFinite(value)) {
      kinds[size] = 2;
      nums[size] = value;
    } else {
      kinds[size] = 1;
    }
    size += 1;
  }
  const accessor: GridAccessor = { usedBounds: bounds, merges: sheet.merges, ...contentProbe(sheet) };
  const hidden = hiddenRowsOf(sheet);
  return {
    size,
    rows: rows.subarray(0, size),
    cols: cols.subarray(0, size),
    kinds: kinds.subarray(0, size),
    nums: nums.subarray(0, size),
    used: bounds ? getUsedRange(accessor) : null,
    hiddenRows: hidden.set,
    hiddenSorted: hidden.sorted,
  };
}
