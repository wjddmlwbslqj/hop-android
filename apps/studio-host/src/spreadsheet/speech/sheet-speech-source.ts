import type { RangeCoord } from '../engine/cell-ref';
import { resolveDataRegion } from '../engine/data-region';
import { getUsedRange, isSingleCell, sheetAccessor, trimTitleRows } from '../engine/ranges';
import type { Workbook } from '../engine/workbook-model';
import type { SheetSpeechLabels } from './sheet-speech';
import { buildSelectionSpeech } from './sheet-speech-selection';

/** What the reader speaks: the current selection, or the whole sheet (its used range). */
export type SheetSpeechScope = 'selection' | 'sheet';

export interface SheetSpeechSelection {
  sheetIndex: number;
  range: RangeCoord;
}

/** One utterance plus where it came from, so a reader can highlight the row being spoken. */
export interface SheetSpeechUnitInfo {
  text: string;
  sheetIndex: number;
  /** 0-based sheet row the utterance belongs to. */
  row: number;
  /** First and last column of the spoken block (reveal selects `row` over these columns). */
  col: number;
  endCol: number;
  isHeader: boolean;
}

export interface SheetSpeechRequest {
  workbook: Workbook;
  selection: SheetSpeechSelection;
  scope: SheetSpeechScope;
  labels: SheetSpeechLabels;
  maxUnits?: number;
}

function rangeToRead(request: SheetSpeechRequest): RangeCoord | null {
  const sheet = request.workbook.sheets[request.selection.sheetIndex];
  if (!sheet) return null;
  if (request.scope === 'selection') return request.selection.range;
  const used = getUsedRange(sheet);
  if (!used) return null;
  // Title rows above the table are not data; skipping them lets the header row supply the column words.
  return trimTitleRows(sheetAccessor(sheet), used).range;
}

/**
 * Rows of a sheet as spoken sentences ("헤더 값, 헤더 값"), numbers and dates exactly as displayed.
 * A single selected cell reads the table around it; a block reads those rows; `scope: 'sheet'`
 * reads everything the sheet holds. Returns [] when there is nothing to read.
 */
export function collectSheetSpeechUnits(request: SheetSpeechRequest): SheetSpeechUnitInfo[] {
  const { workbook, selection, labels } = request;
  const sheet = workbook.sheets[selection.sheetIndex];
  const range = rangeToRead(request);
  if (!sheet || !range) return [];
  const span = isSingleCell(range, sheet.merges) ? resolveDataRegion(sheet, range) : range;
  const speech = buildSelectionSpeech(workbook, { sheetIndex: selection.sheetIndex, range }, labels, {
    maxUnits: request.maxUnits,
  });
  return speech.units.map((unit) => ({
    text: unit.text,
    sheetIndex: selection.sheetIndex,
    row: unit.sheetRow,
    col: span.startCol,
    endCol: span.endCol,
    isHeader: unit.isHeader,
  }));
}
