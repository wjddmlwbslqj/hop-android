import { normalizeRange, type RangeCoord } from './cell-ref';
import { computeHiddenFilterRows } from './data-ops';
import { formatCellValue } from './number-format';
import { parseCellKey, type CellData, type Worksheet } from './workbook-model';

/**
 * Pure range helpers shared by sort/filter, table transfer, print, stats and speech.
 *
 * Everything works against a tiny {@link GridAccessor}, so the same code runs on the real
 * workbook model ({@link sheetAccessor}) and on hand-written fakes in tests.
 */
export interface GridAccessor {
  /** true when the cell holds anything (formula, constant or a computed value). */
  hasContent(row: number, col: number): boolean;
  /** Bounding box of every cell with content (merges NOT included); null for an empty grid. */
  readonly usedBounds: RangeCoord | null;
  readonly merges?: readonly RangeCoord[];
  isRowHidden?(row: number): boolean;
  isColHidden?(col: number): boolean;
  /** Displayed text of a cell, used only to report dropped title rows. */
  textAt?(row: number, col: number): string;
  isNumericAt?(row: number, col: number): boolean;
}

export type SheetLike = Worksheet | GridAccessor;

export function isCellNonEmpty(cell: CellData | undefined): boolean {
  if (!cell) return false;
  if (cell.raw !== '') return true;
  return cell.value !== null && cell.value !== undefined && cell.value !== '';
}

export function sheetAccessor(sheet: Worksheet): GridAccessor {
  let usedBounds: RangeCoord | null = null;
  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (!isCellNonEmpty(cell)) continue;
    const pos = parseCellKey(key);
    if (!pos) continue;
    usedBounds = usedBounds
      ? {
          startRow: Math.min(usedBounds.startRow, pos.row),
          startCol: Math.min(usedBounds.startCol, pos.col),
          endRow: Math.max(usedBounds.endRow, pos.row),
          endCol: Math.max(usedBounds.endCol, pos.col),
        }
      : { startRow: pos.row, startCol: pos.col, endRow: pos.row, endCol: pos.col };
  }
  const filterHidden = computeHiddenFilterRows(sheet);
  const cellAt = (r: number, c: number): CellData | undefined => sheet.cells[`${r}:${c}`];
  return {
    usedBounds,
    merges: sheet.merges,
    hasContent: (r, c) => isCellNonEmpty(cellAt(r, c)),
    isRowHidden: (r) => filterHidden.has(r) || sheet.rowHeights[r] === 0,
    isColHidden: (c) => sheet.colWidths[c] === 0,
    textAt: (r, c) => {
      const cell = cellAt(r, c);
      return cell ? formatCellValue(cell.value, cell.style?.numFmt).text : '';
    },
    isNumericAt: (r, c) => typeof cellAt(r, c)?.value === 'number',
  };
}

export function toAccessor(src: SheetLike): GridAccessor {
  return 'cells' in src ? sheetAccessor(src) : src;
}

export function isSingleCell(range: RangeCoord, merges?: readonly RangeCoord[]): boolean {
  const n = normalizeRange({ row: range.startRow, col: range.startCol }, { row: range.endRow, col: range.endCol });
  if (n.startRow === n.endRow && n.startCol === n.endCol) return true;
  return (merges ?? []).some((m) => sameRange(m, n));
}

export function sameRange(a: RangeCoord, b: RangeCoord): boolean {
  return a.startRow === b.startRow && a.startCol === b.startCol && a.endRow === b.endRow && a.endCol === b.endCol;
}

export function unionRange(a: RangeCoord, b: RangeCoord): RangeCoord {
  return {
    startRow: Math.min(a.startRow, b.startRow),
    startCol: Math.min(a.startCol, b.startCol),
    endRow: Math.max(a.endRow, b.endRow),
    endCol: Math.max(a.endCol, b.endCol),
  };
}

export function rangesIntersect(a: RangeCoord, b: RangeCoord): boolean {
  return a.startRow <= b.endRow && a.endRow >= b.startRow && a.startCol <= b.endCol && a.endCol >= b.startCol;
}

export function cellRange(row: number, col: number): RangeCoord {
  return { startRow: row, startCol: col, endRow: row, endCol: col };
}
