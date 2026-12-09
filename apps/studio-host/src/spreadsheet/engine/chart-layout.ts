import type { RangeCoord } from './cell-ref';
import { getCell, type CellValue, type Worksheet } from './workbook-model';

/**
 * How a chart's source range is split into header / categories / series.
 *
 * Rules (shared by the sheet chart renderer and the `.xlsx` chart writer):
 *  - header row  = first row, when some column has text there above a number;
 *  - category column = first column, when it is mostly text, or its header cell is blank, or it is a
 *    monotonic run of years (1900..2100); otherwise it is a series and categories are 1..n;
 *  - series = remaining columns that contain at least one number below the header.
 */
export interface ChartLayout {
  headerRow: number | null;
  catCol: number | null;
  seriesCols: number[];
  firstRow: number;
  lastRow: number;
}

export function isNumberValue(value: CellValue | undefined): value is number {
  return typeof value === 'number' && Number.isFinite(value);
}

export function isTextValue(value: CellValue | undefined): boolean {
  return typeof value === 'string' && value !== '';
}

function valueAt(sheet: Worksheet, row: number, col: number): CellValue {
  return getCell(sheet, row, col)?.value ?? null;
}

function findHeaderRow(sheet: Worksheet, range: RangeCoord): number | null {
  if (range.endRow - range.startRow < 1) return null;
  for (let col = range.startCol; col <= range.endCol; col += 1) {
    if (isTextValue(valueAt(sheet, range.startRow, col)) && isNumberValue(valueAt(sheet, range.startRow + 1, col))) {
      return range.startRow;
    }
  }
  return null;
}

function isYearRun(values: number[]): boolean {
  if (values.length < 2) return false;
  if (!values.every((v) => Number.isInteger(v) && v >= 1900 && v <= 2100)) return false;
  const rising = values.every((v, i) => i === 0 || v > values[i - 1]);
  const falling = values.every((v, i) => i === 0 || v < values[i - 1]);
  return rising || falling;
}

function firstColumnIsCategories(sheet: Worksheet, range: RangeCoord, headerRow: number | null, firstRow: number): boolean {
  let texts = 0;
  const numbers: number[] = [];
  for (let row = firstRow; row <= range.endRow; row += 1) {
    const value = valueAt(sheet, row, range.startCol);
    if (isTextValue(value)) texts += 1;
    else if (isNumberValue(value)) numbers.push(value);
  }
  if (texts > 0 && texts >= numbers.length) return true;
  if (headerRow !== null) {
    const corner = valueAt(sheet, headerRow, range.startCol);
    if (corner === null || corner === '') return true;
  }
  return isYearRun(numbers);
}

function columnHasNumbers(sheet: Worksheet, col: number, firstRow: number, lastRow: number): boolean {
  for (let row = firstRow; row <= lastRow; row += 1) {
    if (isNumberValue(valueAt(sheet, row, col))) return true;
  }
  return false;
}

export function deriveChartLayout(sheet: Worksheet, range: RangeCoord): ChartLayout {
  const headerRow = findHeaderRow(sheet, range);
  const firstRow = headerRow === null ? range.startRow : range.startRow + 1;
  const hasCats = range.endCol > range.startCol && firstColumnIsCategories(sheet, range, headerRow, firstRow);
  const catCol = hasCats ? range.startCol : null;
  const seriesCols: number[] = [];
  for (let col = range.startCol + (hasCats ? 1 : 0); col <= range.endCol; col += 1) {
    if (columnHasNumbers(sheet, col, firstRow, range.endRow)) seriesCols.push(col);
  }
  return { headerRow, catCol, seriesCols, firstRow, lastRow: range.endRow };
}
