import { expandToRegion, sheetAccessor, trimTitleRows } from '../engine/ranges';
import type { Workbook } from '../engine/workbook-model';
import { getSheetTableForTransfer } from '../transfer/table-transfer';
import type { TableSnapshot, TransferSelection } from '../transfer/types';
import { buildSpeechUnits, type SheetSpeechLabels, type SpeechUnit } from './sheet-speech';

export interface SelectionSpeechOptions {
  maxUnits?: number;
  maxUnitChars?: number;
  /** Rows read at most (default 500). */
  maxRows?: number;
}

export interface SelectionSpeech {
  units: SpeechUnit[];
  /** The column headers were taken from the table the selection belongs to. */
  usedHeaders: boolean;
}

const EMPTY: SelectionSpeech = { units: [], usedHeaders: false };

/**
 * Header row of the table around the selection's first cell: its first row (after title rows)
 * when it consists of text only and the selection does not start below the table. Null otherwise.
 */
function tableHeaderRow(workbook: Workbook, selection: TransferSelection, firstRow: number): number | null {
  const sheet = workbook.sheets[selection.sheetIndex ?? workbook.activeSheetIndex];
  if (!sheet) return null;
  const accessor = sheetAccessor(sheet);
  const anchor = { startRow: selection.range.startRow, startCol: selection.range.startCol, endRow: selection.range.startRow, endCol: selection.range.startCol };
  const table = trimTitleRows(accessor, expandToRegion(accessor, anchor)).range;
  const row = table.startRow;
  if (firstRow < row || firstRow > table.endRow) return null;
  let filled = 0;
  for (let c = table.startCol; c <= table.endCol; c += 1) {
    if (!accessor.hasContent(row, c)) continue;
    if (accessor.isNumericAt?.(row, c)) return null;
    filled += 1;
  }
  return filled > 0 ? row : null;
}

function withHeaderRow(workbook: Workbook, selection: TransferSelection, snapshot: TableSnapshot, row: number): TableSnapshot {
  const sheet = workbook.sheets[selection.sheetIndex ?? workbook.activeSheetIndex];
  const accessor = sheetAccessor(sheet);
  const cols = snapshot.sourceCols ?? [];
  return {
    ...snapshot,
    rows: snapshot.rows + 1,
    cells: [cols.map((c) => ({ text: accessor.textAt?.(row, c) ?? '' })), ...snapshot.cells],
    sourceRows: [row, ...(snapshot.sourceRows ?? [])],
  };
}

/**
 * Reading text for the current selection: a single cell reads its whole table (title rows
 * skipped), a block reads those rows. A block below its table's header row still gets the
 * header words per value, without re-announcing the header sentence.
 */
export function buildSelectionSpeech(
  workbook: Workbook,
  selection: TransferSelection,
  labels: SheetSpeechLabels,
  opts: SelectionSpeechOptions = {},
): SelectionSpeech {
  const table = getSheetTableForTransfer(workbook, selection, {
    maxRows: opts.maxRows ?? 500,
    maxCols: 30,
    conditionalColors: false,
  });
  if (!table) return EMPTY;
  const speechOpts = { labels, maxUnits: opts.maxUnits, maxUnitChars: opts.maxUnitChars };
  if (table.autoExpanded) {
    return { units: buildSpeechUnits(table.snapshot, { ...speechOpts, headerRow: table.hasHeaderRow }), usedHeaders: table.hasHeaderRow };
  }
  const firstRow = table.snapshot.sourceRows?.[0] ?? table.range.startRow;
  const headerRow = tableHeaderRow(workbook, selection, firstRow);
  if (headerRow === null) {
    return { units: buildSpeechUnits(table.snapshot, { ...speechOpts, headerRow: false }), usedHeaders: false };
  }
  if (headerRow === firstRow) {
    return { units: buildSpeechUnits(table.snapshot, { ...speechOpts, headerRow: true }), usedHeaders: true };
  }
  const combined = withHeaderRow(workbook, selection, table.snapshot, headerRow);
  return {
    units: buildSpeechUnits(combined, { ...speechOpts, headerRow: true, announceHeader: false }),
    usedHeaders: true,
  };
}
