/**
 * Clipboard text of the side sheet: the selection as tab/newline separated VISIBLE text (what the grid shows) and
 * the matrix of a pasted text. Pure; the DOM wiring (copy/cut/paste events) lives in `editor-view.ts`.
 */
import type { RangeCoord } from '../engine/cell-ref';
import { formatCellValue } from '../engine/number-format';
import { parseTsvClipboard, serializeRangeToTsv, type Worksheet } from '../engine/workbook-model';

/** Upper bound of pasted cells; guards against pasting a whole spreadsheet into a side pane. */
export const MAX_PASTE_CELLS = 5000;

export function selectionToTsv(sheet: Worksheet, range: RangeCoord): string {
  return serializeRangeToTsv(sheet, range, (cell) => (cell ? formatCellValue(cell.value, cell.style?.numFmt).text : ''));
}

/** Matrix of a pasted text, or null when it is empty or larger than `MAX_PASTE_CELLS`. */
export function parsePastedMatrix(text: string): string[][] | null {
  if (!text) return null;
  const matrix = parseTsvClipboard(text);
  const cells = matrix.reduce((sum, line) => sum + line.length, 0);
  if (cells === 0 || cells > MAX_PASTE_CELLS) return null;
  return matrix;
}
