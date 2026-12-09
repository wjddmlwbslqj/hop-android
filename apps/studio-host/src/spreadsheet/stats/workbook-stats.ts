import { formatRangeRef, type RangeCoord } from '../engine/cell-ref';
import { getUsedRange, isCellNonEmpty } from '../engine/ranges';
import { isCellError, type Workbook, type Worksheet } from '../engine/workbook-model';
import { aggregateSelection, emptyAggregate, normalizedSelection, type SelectionAggregate } from './selection-aggregate';
import { buildSheetStatsIndex, type SheetStatsIndex } from './sheet-stats-index';

export type { SelectionAggregate } from './selection-aggregate';

export interface SheetStatsEntry {
  name: string;
  /** Cells with a formula, a constant or a computed value. */
  usedCells: number;
  formulaCells: number;
  errorCells: number;
  numericCells: number;
  textCells: number;
  charts: number;
  /** Bounding box of the content (null for an empty sheet). */
  usedRange: RangeCoord | null;
  /** A1-style label of `usedRange`, empty for an empty sheet. */
  usedRangeLabel: string;
}

export interface WorkbookStats {
  sheets: number;
  usedCells: number;
  formulaCells: number;
  errorCells: number;
  numericCells: number;
  textCells: number;
  charts: number;
  mergedAreas: number;
  conditionalRules: number;
  commentCells: number;
  perSheet: SheetStatsEntry[];
  activeSheet: SheetStatsEntry | null;
}

function chartIds(value: unknown): string[] {
  if (!Array.isArray(value)) return [];
  return value.map((item, i) => {
    const id = (item as { id?: unknown } | null)?.id;
    return typeof id === 'string' ? id : `#${i}`;
  });
}

function sheetEntry(sheet: Worksheet): SheetStatsEntry {
  let usedCells = 0;
  let formulaCells = 0;
  let errorCells = 0;
  let numericCells = 0;
  let textCells = 0;
  for (const cell of Object.values(sheet.cells)) {
    if (!isCellNonEmpty(cell)) continue;
    usedCells += 1;
    if (cell.raw.startsWith('=')) formulaCells += 1;
    if (isCellError(cell.value)) errorCells += 1;
    else if (typeof cell.value === 'number') numericCells += 1;
    else if (typeof cell.value === 'string' && cell.value !== '') textCells += 1;
  }
  const usedRange = getUsedRange(sheet);
  return {
    name: sheet.name,
    usedCells,
    formulaCells,
    errorCells,
    numericCells,
    textCells,
    charts: chartIds(sheet.charts).length,
    usedRange,
    usedRangeLabel: usedRange
      ? formatRangeRef(usedRange.startRow, usedRange.startCol, usedRange.endRow, usedRange.endCol)
      : '',
  };
}

/** Charts that only exist in an optional workbook-level list (not already counted per sheet). */
function extraWorkbookCharts(workbook: Workbook): number {
  const known = new Set(workbook.sheets.flatMap((s) => chartIds(s.charts)));
  return chartIds((workbook as { charts?: unknown }).charts).filter((id) => !known.has(id)).length;
}

/**
 * Whole-workbook counters for the stats popup. Reads only what is stored (no recalculation), so
 * error counts are as fresh as the last recalculation of the host.
 */
export function computeWorkbookStats(workbook: Workbook): WorkbookStats {
  const perSheet = workbook.sheets.map(sheetEntry);
  const sum = (pick: (e: SheetStatsEntry) => number) => perSheet.reduce((acc, e) => acc + pick(e), 0);
  return {
    sheets: workbook.sheets.length,
    usedCells: sum((e) => e.usedCells),
    formulaCells: sum((e) => e.formulaCells),
    errorCells: sum((e) => e.errorCells),
    numericCells: sum((e) => e.numericCells),
    textCells: sum((e) => e.textCells),
    charts: sum((e) => e.charts) + extraWorkbookCharts(workbook),
    mergedAreas: workbook.sheets.reduce((acc, s) => acc + (s.merges?.length ?? 0), 0),
    conditionalRules: workbook.sheets.reduce((acc, s) => acc + (s.conditionalRules?.length ?? 0), 0),
    commentCells: workbook.sheets.reduce((acc, s) => acc + Object.values(s.cells).filter((c) => Boolean(c.note)).length, 0),
    perSheet,
    activeSheet: perSheet[workbook.activeSheetIndex] ?? perSheet[0] ?? null,
  };
}

/**
 * Count / sum / average / min / max of a selection (what the status bar shows). Filter-hidden
 * rows are excluded; the range is clamped to the sheet's content so a "select all" stays cheap.
 *
 * Without `index` the sheet is scanned once per call (fine for one-shot callers and tests). The
 * live UI passes the per-revision index from `stats-cache.ts`, which makes a selection change
 * independent of the sheet size.
 */
export function computeSelectionStats(
  workbook: Workbook,
  range: RangeCoord,
  sheetIndex: number = workbook.activeSheetIndex,
  index?: SheetStatsIndex,
): SelectionAggregate {
  const sheet = workbook.sheets[sheetIndex];
  if (!sheet) return emptyAggregate(normalizedSelection(range));
  return aggregateSelection(sheet, index ?? buildSheetStatsIndex(sheet), range);
}
