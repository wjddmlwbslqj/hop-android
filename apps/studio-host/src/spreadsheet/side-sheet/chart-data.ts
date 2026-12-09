/**
 * Chart mode data model: the side sheet's workbook <-> `ChartSpec` (src/charts/chart-spec.ts).
 *
 * Layout, `orientation: 'columns'` (default): row 0 = series names (B1..), column A = category labels (A2..),
 * values below. `orientation: 'rows'` reads the same cells transposed (row 0 = categories, column A = series
 * names). Cell VALUES are used, so formulas (=SUM, ...) work; blank cells are 0, non-numeric cells are 0 and
 * reported, trailing completely empty series/categories are ignored.
 */
import { DEFAULT_CHART_PALETTE, MAX_CHART_CATEGORIES, MAX_CHART_SERIES, isCircularKind, normalizeChartSpec, type ChartKind, type ChartSpec } from '../../charts/chart-spec';
import { formatCellValue } from '../engine/number-format';
import { cellKey, createEmptySheet, createWorkbook, getCell, GRID_MAX_COLS, GRID_MAX_ROWS, isCellError, type CellData, type Workbook, type Worksheet } from '../engine/workbook-model';
import { recalculateWorkbook } from '../engine/calc-engine';
import type { Bounds, EditorLimits, Pos } from './editor-math';
import { defaultColumnWidth, plainTextCell } from './table-workbook';
import type { ChartOrientation } from './types';

export type ChartIssueCode = 'no-numeric-data' | 'too-many-series' | 'too-many-categories' | 'non-numeric-cells' | 'circular-first-series';

export interface ChartIssue {
  code: ChartIssueCode;
  /** Apply is disabled while a blocking issue exists. */
  blocking: boolean;
  /** Number of affected cells (`non-numeric-cells`). */
  count?: number;
  /** Cap that was exceeded (`too-many-*`). */
  max?: number;
}

export interface ChartLabels {
  series(n: number): string;
  category(n: number): string;
}

export interface ChartLimits {
  maxCategories: number;
  maxSeries: number;
}

export const DEFAULT_CHART_LIMITS: ChartLimits = { maxCategories: 60, maxSeries: 12 };

export interface ChartExtractOptions {
  orientation: ChartOrientation;
  kind: ChartKind;
  title: string;
  legend: boolean;
  labels: ChartLabels;
  limits: ChartLimits;
  palette?: readonly string[];
  /** Colors of an existing chart by series index; keeps customised colors when only data changes. */
  keepColors?: ReadonlyArray<string | undefined>;
}

export interface ChartExtraction {
  spec: ChartSpec;
  issues: ChartIssue[];
  seriesCount: number;
  categoryCount: number;
  numericCells: number;
}

interface SheetLayout {
  /** Series / categories that fit into `bounds` (excluding the header row/column). */
  serCount: number;
  catCount: number;
  serName(j: number): Pos;
  catLabel(i: number): Pos;
  value(i: number, j: number): Pos;
}

function layoutFor(orientation: ChartOrientation, bounds: Bounds): SheetLayout {
  if (orientation === 'columns') {
    return {
      serCount: Math.max(0, bounds.cols - 1),
      catCount: Math.max(0, bounds.rows - 1),
      serName: (j) => ({ row: 0, col: j + 1 }),
      catLabel: (i) => ({ row: i + 1, col: 0 }),
      value: (i, j) => ({ row: i + 1, col: j + 1 }),
    };
  }
  return {
    serCount: Math.max(0, bounds.rows - 1),
    catCount: Math.max(0, bounds.cols - 1),
    serName: (j) => ({ row: j + 1, col: 0 }),
    catLabel: (i) => ({ row: 0, col: i + 1 }),
    value: (i, j) => ({ row: j + 1, col: i + 1 }),
  };
}

function labelText(cell: CellData | undefined): string {
  if (!cell || cell.value === null || isCellError(cell.value)) return '';
  return formatCellValue(cell.value, cell.style?.numFmt).text.trim();
}

function isBlank(cell: CellData | undefined): boolean {
  return !cell || cell.value === null || cell.value === '';
}

interface Reading {
  value: number;
  numeric: boolean;
  blank: boolean;
}

function readValue(cell: CellData | undefined): Reading {
  if (isBlank(cell)) return { value: 0, numeric: false, blank: true };
  const value = cell?.value;
  if (typeof value === 'number' && Number.isFinite(value)) return { value, numeric: true, blank: false };
  return { value: 0, numeric: false, blank: false };
}

function lastUsedIndex(count: number, used: (index: number) => boolean): number {
  for (let i = count - 1; i >= 0; i -= 1) if (used(i)) return i;
  return -1;
}

function grid(sheet: Worksheet, at: Pos): CellData | undefined {
  return getCell(sheet, at.row, at.col);
}

/** Series / category counts after dropping trailing empty ones. */
function usedExtent(sheet: Worksheet, layout: SheetLayout): { serCount: number; catCount: number } {
  const seriesUsed = (j: number) =>
    !isBlank(grid(sheet, layout.serName(j))) || Array.from({ length: layout.catCount }, (_v, i) => i).some((i) => !isBlank(grid(sheet, layout.value(i, j))));
  const serCount = lastUsedIndex(layout.serCount, seriesUsed) + 1;
  const categoryUsed = (i: number) =>
    !isBlank(grid(sheet, layout.catLabel(i))) || Array.from({ length: serCount }, (_v, j) => j).some((j) => !isBlank(grid(sheet, layout.value(i, j))));
  return { serCount, catCount: lastUsedIndex(layout.catCount, categoryUsed) + 1 };
}

function collectIssues(extent: { series: number; categories: number }, found: { series: number; categories: number; numeric: number; nonNumeric: number }, opts: ChartExtractOptions): ChartIssue[] {
  const issues: ChartIssue[] = [];
  if (found.numeric === 0) issues.push({ code: 'no-numeric-data', blocking: true });
  if (extent.series > found.series) issues.push({ code: 'too-many-series', blocking: false, max: found.series });
  if (extent.categories > found.categories) issues.push({ code: 'too-many-categories', blocking: false, max: found.categories });
  if (found.nonNumeric > 0) issues.push({ code: 'non-numeric-cells', blocking: false, count: found.nonNumeric });
  if (isCircularKind(opts.kind) && found.series > 1) issues.push({ code: 'circular-first-series', blocking: false });
  return issues;
}

/** Reads the chart out of the (already recalculated) sheet. */
export function extractChartSpec(sheet: Worksheet, bounds: Bounds, opts: ChartExtractOptions): ChartExtraction {
  const layout = layoutFor(opts.orientation, bounds);
  const extent = usedExtent(sheet, layout);
  const maxSeries = Math.max(1, Math.min(opts.limits.maxSeries, MAX_CHART_SERIES));
  const maxCategories = Math.max(1, Math.min(opts.limits.maxCategories, MAX_CHART_CATEGORIES));
  const serCount = Math.min(extent.serCount, maxSeries);
  const catCount = Math.min(extent.catCount, maxCategories);
  let numeric = 0;
  let nonNumeric = 0;
  const categories = Array.from({ length: catCount }, (_v, i) => labelText(grid(sheet, layout.catLabel(i))) || opts.labels.category(i + 1));
  const series = Array.from({ length: serCount }, (_v, j) => {
    const values = Array.from({ length: catCount }, (_w, i) => {
      const reading = readValue(grid(sheet, layout.value(i, j)));
      if (reading.numeric) numeric += 1;
      else if (!reading.blank) nonNumeric += 1;
      return reading.value;
    });
    const keep = opts.keepColors?.[j];
    return { name: labelText(grid(sheet, layout.serName(j))) || opts.labels.series(j + 1), values, ...(keep ? { color: keep } : {}) };
  });
  const spec = normalizeChartSpec({
    kind: opts.kind,
    title: opts.title,
    categories,
    series,
    legend: opts.legend,
    ...(opts.palette ? { palette: opts.palette } : {}),
  });
  const issues = collectIssues(
    { series: extent.serCount, categories: extent.catCount },
    { series: serCount, categories: catCount, numeric, nonNumeric },
    opts,
  );
  return { spec, issues, seriesCount: serCount, categoryCount: catCount, numericCells: numeric };
}

function numberCell(value: number): CellData {
  return { raw: String(value), value };
}

function headerCell(text: string): CellData {
  return plainTextCell(text, { bold: true, hAlign: 'center' });
}

function labelCell(text: string): CellData {
  return plainTextCell(text, { bold: true });
}

export function chartBoundsFor(spec: ChartSpec, orientation: ChartOrientation): Bounds {
  const cats = Math.max(1, spec.categories.length);
  const sers = Math.max(1, spec.series.length);
  return orientation === 'columns' ? { rows: cats + 1, cols: sers + 1 } : { rows: sers + 1, cols: cats + 1 };
}

/** Chart -> editable workbook (the inverse of `extractChartSpec`). */
export function workbookFromChartSpec(spec: ChartSpec, orientation: ChartOrientation, sheetName: string): { workbook: Workbook; bounds: Bounds } {
  const clean = normalizeChartSpec(spec);
  const bounds = chartBoundsFor(clean, orientation);
  const layout = layoutFor(orientation, bounds);
  const sheet = createEmptySheet(sheetName, 'chart-sheet');
  sheet.showGridlines = true;
  for (let c = 0; c < bounds.cols; c += 1) sheet.colWidths[c] = defaultColumnWidth(bounds.cols);
  sheet.colWidths[0] = Math.max(sheet.colWidths[0] ?? 0, 96);
  clean.categories.forEach((label, i) => {
    const at = layout.catLabel(i);
    sheet.cells[cellKey(at.row, at.col)] = orientation === 'columns' ? labelCell(label) : headerCell(label);
  });
  clean.series.forEach((s, j) => {
    const at = layout.serName(j);
    sheet.cells[cellKey(at.row, at.col)] = orientation === 'columns' ? headerCell(s.name) : labelCell(s.name);
    s.values.forEach((value, i) => {
      const cell = layout.value(i, j);
      sheet.cells[cellKey(cell.row, cell.col)] = numberCell(value);
    });
  });
  const workbook = createWorkbook('chart-data.xlsx', [sheet]);
  recalculateWorkbook(workbook);
  return { workbook, bounds };
}

export interface SampleLabels extends ChartLabels {
  sampleSeries(n: number): string;
  sampleCategory(n: number): string;
}

/** Starting data of a new chart: 4 categories x 2 series. */
export function sampleChartSpec(kind: ChartKind, labels: SampleLabels): ChartSpec {
  return normalizeChartSpec({
    kind,
    title: '',
    categories: [1, 2, 3, 4].map((n) => labels.sampleCategory(n)),
    series: [
      { name: labels.sampleSeries(1), values: [120, 150, 180, 210] },
      { name: labels.sampleSeries(2), values: [100, 160, 140, 230] },
    ],
    legend: true,
  });
}

/** Limits that always fit the existing data (an imported chart can be larger than the defaults). */
export function resolveChartLimits(base: ChartLimits | undefined, spec: ChartSpec | undefined): ChartLimits {
  const limits = base ?? DEFAULT_CHART_LIMITS;
  return {
    maxCategories: Math.min(MAX_CHART_CATEGORIES, Math.max(limits.maxCategories, spec?.categories.length ?? 0)),
    maxSeries: Math.min(MAX_CHART_SERIES, Math.max(limits.maxSeries, spec?.series.length ?? 0)),
  };
}

/** Editor size limits for a chart; symmetric enough that switching orientation never prunes data. */
export function chartEditorLimits(limits: ChartLimits, orientation: ChartOrientation, bounds: Bounds): EditorLimits {
  const rowsFor = orientation === 'columns' ? limits.maxCategories + 1 : limits.maxSeries + 1;
  const colsFor = orientation === 'columns' ? limits.maxSeries + 1 : limits.maxCategories + 1;
  return { maxRows: Math.min(GRID_MAX_ROWS, Math.max(rowsFor, bounds.rows)), maxCols: Math.min(GRID_MAX_COLS, Math.max(colsFor, bounds.cols)) };
}

export const DEFAULT_PREVIEW_SIZE = { width: 640, height: 380 };
export { DEFAULT_CHART_PALETTE };
