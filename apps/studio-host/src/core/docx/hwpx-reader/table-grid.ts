export interface CellGeometry {
  row: number;
  col: number;
  rowSpan: number;
  colSpan: number;
  /** Cell width in HWPUNIT (`hp:cellSz@width`). */
  width: number;
}

const MIN_COLUMN_WIDTH = 100;
const FALLBACK_COLUMN_WIDTH = 4000;

/**
 * Derives grid column widths from cell widths. Each cell fixes the distance
 * between two column boundaries; boundaries are propagated from the left edge
 * (narrow cells first, so single-column cells win over spanning ones) and any
 * boundary no cell pins down is interpolated.
 */
export function columnWidths(cells: CellGeometry[], colCount: number): number[] {
  if (colCount <= 0) return [];
  const bounds = propagateBoundaries(cells, colCount);
  fillUnknownBoundaries(bounds);
  const widths: number[] = [];
  for (let col = 0; col < colCount; col += 1) {
    widths.push(Math.max(MIN_COLUMN_WIDTH, Math.round((bounds[col + 1] ?? 0) - (bounds[col] ?? 0))));
  }
  return widths;
}

function propagateBoundaries(cells: CellGeometry[], colCount: number): Array<number | null> {
  const bounds: Array<number | null> = Array.from({ length: colCount + 1 }, () => null);
  bounds[0] = 0;
  const constraints = cells
    .filter((cell) => cell.width > 0 && cell.col + cell.colSpan <= colCount)
    .sort((a, b) => a.colSpan - b.colSpan || a.row - b.row || a.col - b.col);
  let changed = true;
  while (changed) {
    changed = false;
    for (const cell of constraints) {
      const start = bounds[cell.col];
      const end = bounds[cell.col + cell.colSpan];
      if (start !== null && end === null) {
        bounds[cell.col + cell.colSpan] = start + cell.width;
        changed = true;
      } else if (start === null && end !== null) {
        bounds[cell.col] = end - cell.width;
        changed = true;
      }
    }
  }
  return bounds;
}

function fillUnknownBoundaries(bounds: Array<number | null>): void {
  let previous = 0;
  for (let index = 1; index < bounds.length; index += 1) {
    if (bounds[index] !== null) {
      previous = index;
      continue;
    }
    let next = index + 1;
    while (next < bounds.length && bounds[next] === null) next += 1;
    const from = bounds[previous] ?? 0;
    const step = next < bounds.length ? ((bounds[next] ?? from) - from) / (next - previous) : FALLBACK_COLUMN_WIDTH;
    for (let fill = index; fill < next; fill += 1) bounds[fill] = from + step * (fill - previous);
    index = next - 1;
  }
}
