import type { RangeCoord } from '../engine/cell-ref';
import { getUsedRange, sheetAccessor, trimTitleRows } from '../engine/ranges';
import { PRINT_MAX_CELLS, SHEET_MAX_COLS, SHEET_MAX_ROWS } from '../engine/size-caps';
import type { Workbook, Worksheet } from '../engine/workbook-model';
import { getSheetTableForTransfer } from '../transfer/table-transfer';
import type { SheetTransferTable } from '../transfer/types';
import { buildSheetChartsHtml } from './sheet-print-charts';
import { PAPER_A4, buildSheetPrintDocument, pageGeometry } from './print-model';

/** What a print request covers: everything the sheet holds, or the selection (a single cell stands for its table). */
export type SheetPrintScope = 'sheet' | 'selection';

export interface SheetPrintJobRequest {
  workbook: Workbook;
  selection: { sheetIndex: number; range: RangeCoord };
  scope: SheetPrintScope;
  /** Heading above the table of a `'sheet'` print (the sheet name). Omit for none. */
  title?: string;
}

export interface SheetPrintJob {
  /** Markup of the print container (fully escaped / inline styled). */
  html: string;
  /** `@page { ... }` rule for the job. */
  pageCss: string;
  pageCount: number;
  orientation: 'portrait' | 'landscape';
  sheetName: string;
  /** A1-style range that is printed. */
  rangeLabel: string;
  chartCount: number;
  /**
   * Table rows left out because the job would exceed `PRINT_MAX_CELLS` (the last rows of the range);
   * 0 when everything is printed. The caller must tell the user (`ui/sheet-print.ts`).
   */
  omittedRows: number;
  /** Cells whose text was shortened because it is extremely long. */
  shortenedCells: number;
}

const PAGE_MARGIN_MM = 12;
/** A merged title cell or two above a header row are repeated with it (Excel "print titles"). */
const MIN_HEADER_CELLS = 2;

function pickTable(req: SheetPrintJobRequest, sheet: Worksheet): SheetTransferTable | null {
  // The sheet's own format limits, not the grid's: a printout covers the whole used range (sh-06).
  const caps = { sheetIndex: req.selection.sheetIndex, maxRows: SHEET_MAX_ROWS, maxCols: SHEET_MAX_COLS, maxCellChars: 20000 };
  if (req.scope === 'sheet') {
    const used = getUsedRange(sheet);
    if (!used) return null;
    // Title rows stay: a sheet prints the way it looks.
    return getSheetTableForTransfer(req.workbook, { sheetIndex: req.selection.sheetIndex, range: used }, { ...caps, autoExpand: false, skipTitleRows: false });
  }
  return getSheetTableForTransfer(req.workbook, { sheetIndex: req.selection.sheetIndex, range: req.selection.range }, caps);
}

function rowHasNumber(sheet: Worksheet, row: number, range: RangeCoord): boolean {
  const accessor = sheetAccessor(sheet);
  for (let col = range.startCol; col <= range.endCol; col += 1) if (accessor.isNumericAt?.(row, col)) return true;
  return false;
}

function filledCells(sheet: Worksheet, row: number, range: RangeCoord): number {
  const accessor = sheetAccessor(sheet);
  let filled = 0;
  for (let col = range.startCol; col <= range.endCol; col += 1) if (accessor.hasContent(row, col)) filled += 1;
  return filled;
}

/**
 * Sheet rows (counted from the printed range's first row) that repeat on every page: the frozen
 * rows when the sheet has any, otherwise the header row of the table (with the title rows above it).
 * 0 when the first rows do not look like a header, or the range is a single row.
 */
export function headerRowsToRepeat(sheet: Worksheet, range: RangeCoord): number {
  const frozen = Math.min(sheet.freeze?.row ?? 0, range.endRow + 1) - range.startRow;
  if (frozen > 0) return Math.min(frozen, range.endRow - range.startRow);
  if (range.endRow <= range.startRow) return 0;
  const header = trimTitleRows(sheetAccessor(sheet), range).range.startRow;
  const textOnly = !rowHasNumber(sheet, header, range) && filledCells(sheet, header, range) >= MIN_HEADER_CELLS;
  if (!textOnly || header >= range.endRow) return 0;
  return header - range.startRow + 1;
}

/** Snapshot rows (hidden rows are not in it) that sit inside the first `sheetRows` rows of `range`. */
function snapshotRowCount(table: SheetTransferTable, range: RangeCoord, sheetRows: number): number {
  const limit = range.startRow + sheetRows;
  return (table.snapshot.sourceRows ?? []).filter((row) => row < limit).length;
}

/**
 * Print-ready markup for the sheet or the selection, or null when there is nothing to print.
 * Pure: the grid is virtualized, so the print container is rebuilt from the model, never the live DOM.
 */
export function buildSheetPrintJob(req: SheetPrintJobRequest): SheetPrintJob | null {
  const sheet = req.workbook.sheets[req.selection.sheetIndex];
  if (!sheet) return null;
  const table = pickTable(req, sheet);
  if (!table) return null;
  const repeat = snapshotRowCount(table, table.range, headerRowsToRepeat(sheet, table.range));
  const doc = buildSheetPrintDocument(table.snapshot, {
    title: req.scope === 'sheet' ? req.title : undefined,
    repeatHeader: repeat,
    orientation: 'auto',
    gridlines: sheet.showGridlines !== false,
    marginMm: PAGE_MARGIN_MM,
    maxCells: PRINT_MAX_CELLS,
  });
  if (!doc) return null;
  const printableMm = pageGeometry(PAPER_A4, doc.orientation, PAGE_MARGIN_MM).printableWidthMm;
  const charts = req.scope === 'sheet' ? buildSheetChartsHtml(req.workbook, req.selection.sheetIndex, printableMm) : { html: '', count: 0 };
  return {
    html: doc.html + charts.html,
    pageCss: doc.pageCss,
    pageCount: doc.pageCount,
    orientation: doc.orientation,
    sheetName: sheet.name,
    rangeLabel: table.rangeLabel,
    chartCount: charts.count,
    omittedRows: (table.snapshot.truncated?.rows ?? 0) + doc.droppedRows,
    shortenedCells: table.snapshot.truncated?.cells ?? 0,
  };
}
