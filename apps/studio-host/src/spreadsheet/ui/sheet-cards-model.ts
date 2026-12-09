/** Pure part of the card view: which rows/columns become cards (DOM-free, unit tested). */
import { getCell, parseCellKey, type Worksheet } from '../engine/workbook-model';

export interface CardsModelOptions {
  /** Logical table size. When set it decides the extent and blank rows still get a card. */
  bounds?: { rows: number; cols: number };
  /** First row that is data (default 1: row 0 is the header). 0 = the table has no header row. */
  firstDataRow?: number;
}

export interface CardsModel {
  maxRow: number;
  maxCol: number;
  firstDataRow: number;
  /** Rows listed as cards, ascending. */
  rows: number[];
}

export function buildCardsModel(sheet: Worksheet, opts: CardsModelOptions = {}): CardsModel {
  const firstDataRow = Math.max(0, Math.trunc(opts.firstDataRow ?? 1));
  let maxRow = 0;
  let maxCol = 0;
  for (const key of Object.keys(sheet.cells)) {
    const pos = parseCellKey(key);
    if (!pos) continue;
    maxRow = Math.max(maxRow, pos.row);
    maxCol = Math.max(maxCol, pos.col);
  }
  if (opts.bounds) {
    maxRow = Math.max(0, opts.bounds.rows - 1);
    maxCol = Math.max(0, opts.bounds.cols - 1);
  }
  const rows: number[] = [];
  for (let r = firstDataRow; r <= maxRow; r += 1) {
    if (opts.bounds || rowHasContent(sheet, r, maxCol)) rows.push(r);
  }
  return { maxRow, maxCol, firstDataRow, rows };
}

function rowHasContent(sheet: Worksheet, row: number, maxCol: number): boolean {
  for (let c = 0; c <= maxCol; c += 1) if (getCell(sheet, row, c)) return true;
  return false;
}

/** 1-based number shown for a data row ("#1" is the first data row whether or not there is a header). */
export function cardNumber(row: number, firstDataRow: number): number {
  return row - firstDataRow + 1;
}
