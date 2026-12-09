import { colIndexToName, parseRangeRef, type RangeCoord } from './cell-ref';

/** A range on a specific sheet of the workbook (index into `Workbook.sheets`). */
export interface SheetRangeRef {
  sheetIndex: number;
  range: RangeCoord;
}

const PLAIN_SHEET_NAME = /^[\p{L}_][\p{L}\p{N}_.]*$/u;
const LOOKS_LIKE_CELL = /^[A-Za-z]{1,3}\d+$/;
const LOOKS_LIKE_R1C1 = /^[Rr]\d*[Cc]?\d*$/;

/** Sheet name as it must appear in a formula (`Sheet1` stays bare, `My Sheet`/`A1`/`it's` are quoted). */
export function quoteSheetName(name: string): string {
  const bare = PLAIN_SHEET_NAME.test(name) && !LOOKS_LIKE_CELL.test(name) && !LOOKS_LIKE_R1C1.test(name);
  const upper = name.toUpperCase();
  if (bare && upper !== 'TRUE' && upper !== 'FALSE') return name;
  return `'${name.replace(/'/g, "''")}'`;
}

function absoluteCell(row: number, col: number): string {
  return `$${colIndexToName(col)}$${row + 1}`;
}

/** `$A$2:$A$6` (single cells have no colon). */
export function formatAbsoluteRange(range: RangeCoord): string {
  const start = absoluteCell(range.startRow, range.startCol);
  if (range.startRow === range.endRow && range.startCol === range.endCol) return start;
  return `${start}:${absoluteCell(range.endRow, range.endCol)}`;
}

/** `'Sheet 1'!$A$2:$A$6` as written in `c:f`. */
export function formatQualifiedRef(sheetName: string, range: RangeCoord): string {
  return `${quoteSheetName(sheetName)}!${formatAbsoluteRange(range)}`;
}

const QUALIFIED_REF = /^(?:'((?:[^']|'')+)'|([^'!:()\s,]+))!(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)$/;

/**
 * Parses a single-area chart formula. Returns null for whole-row/column refs, 3-D refs, unions
 * (`(Sheet1!$A$1,Sheet1!$A$3)`) and anything else the sheet model cannot address.
 */
export function parseQualifiedRef(text: string): { sheetName: string; range: RangeCoord } | null {
  const match = QUALIFIED_REF.exec(text.trim());
  if (!match) return null;
  const range = parseRangeRef(match[3]);
  if (!range) return null;
  const sheetName = match[1] !== undefined ? match[1].replace(/''/g, "'") : match[2];
  return { sheetName, range };
}

/** Stable comparison key for two refs ("$"-insensitive, sheet name case-insensitive). */
export function refKey(ref: { sheetName: string; range: RangeCoord } | null): string {
  if (!ref) return '';
  const { startRow, startCol, endRow, endCol } = ref.range;
  return `${ref.sheetName.toLowerCase()}|${startRow}:${startCol}:${endRow}:${endCol}`;
}
