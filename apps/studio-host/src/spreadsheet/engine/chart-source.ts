import { CHART_PALETTE } from '../../charts/chart-palette';
import { normalizeRange, parseRangeRef, type RangeCoord } from './cell-ref';
import { parseQualifiedRef, type SheetRangeRef } from './chart-refs';
import { deriveChartLayout, isNumberValue, type ChartLayout } from './chart-layout';
import { formatCellValue } from './number-format';
import { getCell, type CellValue, type ChartSeriesSource, type ChartSpec, type Workbook, type Worksheet } from './workbook-model';

/**
 * Resolves a persisted `ChartSpec` against the workbook into concrete series: names, cell formulas
 * (as structured refs) and the current values. Used by the `.xlsx` chart writer so that Excel keeps
 * the chart linked to its cells. Renderers can use it too so that every consumer agrees on layout.
 */

/** Default series palette of sheet charts: the one shared HOP palette. */
export const CHART_SOURCE_COLORS: readonly string[] = CHART_PALETTE;

export interface ResolvedChartSeries {
  name: string;
  nameRef?: SheetRangeRef;
  valueRef?: SheetRangeRef;
  values: Array<number | null>;
  formatCode: string;
  color: string;
}

export interface ResolvedChartCategories {
  labels: string[];
  /** Set when every non-empty category cell is a number. */
  numbers?: Array<number | null>;
  ref?: SheetRangeRef;
  formatCode?: string;
}

export interface ResolvedChart {
  categories: ResolvedChartCategories | null;
  series: ResolvedChartSeries[];
}

function seriesColor(spec: ChartSpec, index: number, preferred?: string): string {
  return spec.colors?.[index] ?? preferred ?? CHART_SOURCE_COLORS[index % CHART_SOURCE_COLORS.length];
}

function displayText(cellValue: CellValue, numFmt: string | undefined): string {
  return formatCellValue(cellValue, numFmt).text;
}

function numberOrNull(value: CellValue): number | null {
  return isNumberValue(value) ? value : null;
}

function firstNumFmt(sheet: Worksheet, col: number, rows: number[]): string | undefined {
  for (const row of rows) {
    const cell = getCell(sheet, row, col);
    if (isNumberValue(cell?.value) && cell?.style?.numFmt) return cell.style.numFmt;
  }
  return undefined;
}

function rowSpan(first: number, last: number): number[] {
  return Array.from({ length: Math.max(0, last - first + 1) }, (_unused, i) => first + i);
}

function columnRef(sheetIndex: number, col: number, firstRow: number, lastRow: number): SheetRangeRef {
  return { sheetIndex, range: { startRow: firstRow, endRow: lastRow, startCol: col, endCol: col } };
}

function resolveCategories(sheet: Worksheet, sheetIndex: number, layout: ChartLayout): ResolvedChartCategories | null {
  if (layout.catCol === null) return null;
  const rows = rowSpan(layout.firstRow, layout.lastRow);
  const cells = rows.map((row) => getCell(sheet, row, layout.catCol as number));
  const labels = cells.map((cell) => displayText(cell?.value ?? null, cell?.style?.numFmt));
  const filled = cells.filter((cell) => cell !== undefined && cell.value !== null && cell.value !== '');
  const allNumeric = filled.length > 0 && filled.every((cell) => isNumberValue(cell?.value));
  return {
    labels,
    ...(allNumeric ? { numbers: cells.map((cell) => numberOrNull(cell?.value ?? null)) } : {}),
    ref: columnRef(sheetIndex, layout.catCol, layout.firstRow, layout.lastRow),
    formatCode: allNumeric ? firstNumFmt(sheet, layout.catCol, rows) : undefined,
  };
}

function resolveRangeSeries(sheet: Worksheet, sheetIndex: number, layout: ChartLayout, spec: ChartSpec): ResolvedChartSeries[] {
  const rows = rowSpan(layout.firstRow, layout.lastRow);
  return layout.seriesCols.map((col, index) => {
    const headerCell = layout.headerRow === null ? undefined : getCell(sheet, layout.headerRow, col);
    const name = headerCell ? displayText(headerCell.value, headerCell.style?.numFmt) : '';
    return {
      name,
      nameRef: layout.headerRow !== null && name !== '' ? columnRef(sheetIndex, col, layout.headerRow, layout.headerRow) : undefined,
      valueRef: columnRef(sheetIndex, col, layout.firstRow, layout.lastRow),
      values: rows.map((row) => numberOrNull(getCell(sheet, row, col)?.value ?? null)),
      formatCode: firstNumFmt(sheet, col, rows) ?? 'General',
      color: seriesColor(spec, index),
    };
  });
}

function resolveSheetRef(wb: Workbook, text: string | undefined): SheetRangeRef | undefined {
  if (!text) return undefined;
  const parsed = parseQualifiedRef(text);
  if (!parsed) return undefined;
  const target = parsed.sheetName.toLowerCase();
  const sheetIndex = wb.sheets.findIndex((sheet) => sheet.name.toLowerCase() === target);
  return sheetIndex < 0 ? undefined : { sheetIndex, range: normalizeRange(
    { row: parsed.range.startRow, col: parsed.range.startCol },
    { row: parsed.range.endRow, col: parsed.range.endCol },
  ) };
}

function cellsOfRef(wb: Workbook, ref: SheetRangeRef): CellValueWithFormat[] {
  const sheet = wb.sheets[ref.sheetIndex];
  const out: CellValueWithFormat[] = [];
  for (let row = ref.range.startRow; row <= ref.range.endRow; row += 1) {
    for (let col = ref.range.startCol; col <= ref.range.endCol; col += 1) {
      const cell = getCell(sheet, row, col);
      out.push({ value: cell?.value ?? null, numFmt: cell?.style?.numFmt });
    }
  }
  return out;
}

interface CellValueWithFormat {
  value: CellValue;
  numFmt: string | undefined;
}

function resolveExplicitSeries(wb: Workbook, def: ChartSeriesSource, spec: ChartSpec, index: number): ResolvedChartSeries {
  const nameRef = resolveSheetRef(wb, def.nameRef);
  const valueRef = resolveSheetRef(wb, def.valRef);
  const nameCell = nameRef ? cellsOfRef(wb, nameRef)[0] : undefined;
  const cells = valueRef ? cellsOfRef(wb, valueRef) : undefined;
  return {
    name: nameCell ? displayText(nameCell.value, nameCell.numFmt) : def.name ?? '',
    nameRef: nameCell ? nameRef : undefined,
    valueRef: cells ? valueRef : undefined,
    values: cells ? cells.map((cell) => numberOrNull(cell.value)) : [...(def.values ?? [])],
    formatCode: cells?.find((cell) => isNumberValue(cell.value) && cell.numFmt)?.numFmt ?? 'General',
    color: seriesColor(spec, index, def.color),
  };
}

function resolveExplicitCategories(wb: Workbook, defs: ChartSeriesSource[]): ResolvedChartCategories | null {
  for (const def of defs) {
    const ref = resolveSheetRef(wb, def.catRef);
    if (ref) {
      const cells = cellsOfRef(wb, ref);
      const filled = cells.filter((cell) => cell.value !== null && cell.value !== '');
      const numeric = filled.length > 0 && filled.every((cell) => isNumberValue(cell.value));
      return {
        labels: cells.map((cell) => displayText(cell.value, cell.numFmt)),
        ...(numeric ? { numbers: cells.map((cell) => numberOrNull(cell.value)) } : {}),
        ref,
        formatCode: numeric ? cells.find((cell) => cell.numFmt)?.numFmt : undefined,
      };
    }
    if (def.categories?.length) {
      return {
        labels: [...def.categories],
        ...(def.categoriesNumeric ? { numbers: def.categories.map((label) => (Number.isFinite(Number(label)) && label !== '' ? Number(label) : null)) } : {}),
      };
    }
  }
  return null;
}

/** `spec.series` (explicit) wins; otherwise the series are derived from `spec.dataRange` on the host sheet. */
export function resolveChartSource(wb: Workbook, hostIndex: number, spec: ChartSpec): ResolvedChart {
  if (spec.series && spec.series.length > 0) {
    return {
      categories: resolveExplicitCategories(wb, spec.series),
      series: spec.series.map((def, index) => resolveExplicitSeries(wb, def, spec, index)),
    };
  }
  const range: RangeCoord | null = parseRangeRef(spec.dataRange);
  const host = wb.sheets[hostIndex];
  if (!range || !host) return { categories: null, series: [] };
  const layout = deriveChartLayout(host, range);
  return {
    categories: resolveCategories(host, hostIndex, layout),
    series: resolveRangeSeries(host, hostIndex, layout, spec),
  };
}
