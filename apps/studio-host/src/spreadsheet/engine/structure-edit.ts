import { formatRangeRef, parseRangeRef, type RangeCoord } from './cell-ref';
import { formatQualifiedRef, parseQualifiedRef } from './chart-refs';
import { applyStructuralEditToFormula, mapIndex, mapSpan, type StructuralEdit } from './structure-refs';
import { cellKey, parseCellKey, type CellData, type ChartSeriesSource, type Workbook, type Worksheet } from './workbook-model';

export type { StructuralEdit } from './structure-refs';

/**
 * Inserting / deleting rows and columns the way a spreadsheet does it. One call updates the edited
 * sheet (cells, merges, row heights / column widths, hidden lines, frozen panes, filter, conditional
 * rules, chart ranges) AND every formula and chart series of every sheet that refers to it, so a
 * `=SUM(A1:A3)` grows, shrinks, moves or turns into `#REF!` instead of silently pointing elsewhere.
 */
function sameName(a: string, b: string): boolean {
  return a.trim().toLowerCase() === b.trim().toLowerCase();
}

function mapRange(range: RangeCoord, edit: StructuralEdit): RangeCoord | null {
  if (edit.axis === 'row') {
    const span = mapSpan(range.startRow, range.endRow, edit);
    return span && { ...range, startRow: span[0], endRow: span[1] };
  }
  const span = mapSpan(range.startCol, range.endCol, edit);
  return span && { ...range, startCol: span[0], endCol: span[1] };
}

function remapCells(sheet: Worksheet, edit: StructuralEdit): void {
  const next: Record<string, CellData> = {};
  for (const [key, cell] of Object.entries(sheet.cells)) {
    const pos = parseCellKey(key);
    if (!pos) continue;
    const moved = mapIndex(edit.axis === 'row' ? pos.row : pos.col, edit);
    if (moved === null) continue;
    next[edit.axis === 'row' ? cellKey(moved, pos.col) : cellKey(pos.row, moved)] = cell;
  }
  sheet.cells = next;
}

function rewriteFormulas(wb: Workbook, edited: Worksheet, edit: StructuralEdit): void {
  for (const sheet of wb.sheets) {
    for (const [key, cell] of Object.entries(sheet.cells)) {
      if (!cell.raw.startsWith('=')) continue;
      const raw = applyStructuralEditToFormula(cell.raw, sheet.name, edited.name, edit);
      if (raw !== cell.raw) sheet.cells[key] = { ...cell, raw };
    }
  }
}

function remapSizes(sizes: Record<number, number>, edit: StructuralEdit): Record<number, number> {
  const next: Record<number, number> = {};
  for (const [key, size] of Object.entries(sizes)) {
    const moved = mapIndex(Number(key), edit);
    if (moved !== null) next[moved] = size;
  }
  return next;
}

/** Frozen line count after the edit (`count` lines are frozen from the top / left). */
function remapFrozen(frozen: number, edit: StructuralEdit): number {
  if (edit.kind === 'insert') return edit.at < frozen ? frozen + edit.count : frozen;
  return frozen - Math.max(0, Math.min(frozen, edit.at + edit.count) - edit.at);
}

function remapMerges(sheet: Worksheet, edit: StructuralEdit): void {
  sheet.merges = sheet.merges
    .map((merge) => mapRange(merge, edit))
    .filter((merge): merge is RangeCoord => merge !== null && (merge.endRow > merge.startRow || merge.endCol > merge.startCol));
}

function remapFilter(sheet: Worksheet, edit: StructuralEdit): void {
  if (!sheet.filter) return;
  const range = mapRange(sheet.filter.range, edit);
  if (!range) {
    sheet.filter = undefined;
    return;
  }
  const columns: Record<number, string[]> = {};
  for (const [key, allowed] of Object.entries(sheet.filter.columns)) {
    const moved = edit.axis === 'col' ? mapIndex(Number(key), edit) : Number(key);
    if (moved !== null) columns[moved] = allowed;
  }
  sheet.filter = { range, columns };
}

function remapOwnChartRange(dataRange: string, edit: StructuralEdit): string {
  const range = parseRangeRef(dataRange);
  if (!range) return dataRange;
  const next = mapRange(range, edit);
  return next ? formatRangeRef(next.startRow, next.startCol, next.endRow, next.endCol) : '';
}

function remapSeriesRef(text: string | undefined, edited: Worksheet, edit: StructuralEdit): string | undefined {
  if (!text) return text;
  const ref = parseQualifiedRef(text);
  if (!ref || !sameName(ref.sheetName, edited.name)) return text;
  const range = mapRange(ref.range, edit);
  return range ? formatQualifiedRef(ref.sheetName, range) : undefined;
}

function remapSeries(series: ChartSeriesSource, edited: Worksheet, edit: StructuralEdit): ChartSeriesSource {
  const next = { ...series };
  for (const key of ['nameRef', 'catRef', 'valRef'] as const) {
    const ref = remapSeriesRef(series[key], edited, edit);
    if (ref === undefined) delete next[key];
    else next[key] = ref;
  }
  return next;
}

function remapCharts(wb: Workbook, edited: Worksheet, edit: StructuralEdit): void {
  for (const sheet of wb.sheets) {
    sheet.charts = sheet.charts.map((chart) => ({
      ...chart,
      ...(sheet === edited ? { dataRange: remapOwnChartRange(chart.dataRange, edit) } : {}),
      ...(chart.series ? { series: chart.series.map((series) => remapSeries(series, edited, edit)) } : {}),
    }));
  }
}

function remapSheetLayout(sheet: Worksheet, edit: StructuralEdit): void {
  if (edit.axis === 'row') sheet.rowHeights = remapSizes(sheet.rowHeights, edit);
  else sheet.colWidths = remapSizes(sheet.colWidths, edit);
  if (sheet.freeze) {
    const key = edit.axis === 'row' ? 'row' : 'col';
    sheet.freeze = { ...sheet.freeze, [key]: remapFrozen(sheet.freeze[key], edit) };
  }
  remapMerges(sheet, edit);
  remapFilter(sheet, edit);
  sheet.conditionalRules = sheet.conditionalRules
    .map((rule) => {
      const range = mapRange(rule.range, edit);
      return range && { ...rule, range };
    })
    .filter((rule): rule is Worksheet['conditionalRules'][number] => rule !== null);
}

/** Applies the edit to `workbook.sheets[sheetIndex]` and to everything that refers to it. */
export function applyStructuralEdit(workbook: Workbook, sheetIndex: number, edit: StructuralEdit): void {
  const edited = workbook.sheets[sheetIndex];
  if (!edited || edit.count < 1 || edit.at < 0) return;
  rewriteFormulas(workbook, edited, edit);
  remapCharts(workbook, edited, edit);
  remapCells(edited, edit);
  remapSheetLayout(edited, edit);
}

export const insertRowsAt = (wb: Workbook, sheetIndex: number, at: number, count = 1): void =>
  applyStructuralEdit(wb, sheetIndex, { axis: 'row', kind: 'insert', at, count });
export const deleteRowsAt = (wb: Workbook, sheetIndex: number, at: number, count = 1): void =>
  applyStructuralEdit(wb, sheetIndex, { axis: 'row', kind: 'delete', at, count });
export const insertColsAt = (wb: Workbook, sheetIndex: number, at: number, count = 1): void =>
  applyStructuralEdit(wb, sheetIndex, { axis: 'col', kind: 'insert', at, count });
export const deleteColsAt = (wb: Workbook, sheetIndex: number, at: number, count = 1): void =>
  applyStructuralEdit(wb, sheetIndex, { axis: 'col', kind: 'delete', at, count });
