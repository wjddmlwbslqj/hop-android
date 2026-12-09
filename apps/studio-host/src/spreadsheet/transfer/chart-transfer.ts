import { chartSpecTruncation, normalizeChartSpec, sheetChartToSpec, type ChartSpec, type ChartTruncation } from '../../charts/chart-spec';
import type { ChartTransfer } from '../../host/workspace-transfer';
import { formatRangeRef, parseRangeRef, type RangeCoord } from '../engine/cell-ref';
import { isNumberValue } from '../engine/chart-layout';
import { resolveChartSource } from '../engine/chart-source';
import { resolveDataRegion } from '../engine/data-region';
import { rangesIntersect } from '../engine/ranges';
import { getCell, type ChartSpec as SheetChart, type ChartType, type Workbook, type Worksheet } from '../engine/workbook-model';

/**
 * Pure glue between sheet charts and the neutral `ChartSpec` (src/charts): what the sheet chart UI
 * draws, what "send chart to slide / document" carries, and how a plain range becomes a chart.
 */

/** The chart a sheet chart object shows right now (series resolved against the live workbook). */
export function buildRenderChartSpec(workbook: Workbook, hostIndex: number, chart: SheetChart): ChartSpec {
  return buildCappedChartSpec(workbook, hostIndex, chart).spec;
}

/** The capped spec plus what the caps dropped (`chartSpecTruncation` of the uncapped data, jr-05). */
function buildCappedChartSpec(workbook: Workbook, hostIndex: number, chart: SheetChart): { spec: ChartSpec; truncated: ChartTruncation | null } {
  const resolved = resolveChartSource(workbook, hostIndex, chart);
  const labels = resolved.categories?.labels ?? [];
  const longest = resolved.series.reduce((max, s) => Math.max(max, s.values.length), 0);
  const count = Math.max(labels.length, longest);
  const data = {
    categories: Array.from({ length: count }, (_unused, i) => labels[i] ?? String(i + 1)),
    series: resolved.series.map((s) => ({ name: s.name, values: s.values.map((v) => v ?? 0), color: s.color })),
  };
  const base = sheetChartToSpec({ type: chart.type, title: chart.title }, data);
  return {
    spec: normalizeChartSpec({ ...base, legend: chart.showLegend !== false }),
    truncated: chartSpecTruncation({ kind: base.kind, ...data }),
  };
}

function hasNumbers(sheet: Worksheet, range: RangeCoord): boolean {
  for (let row = range.startRow; row <= range.endRow; row += 1) {
    for (let col = range.startCol; col <= range.endCol; col += 1) {
      if (isNumberValue(getCell(sheet, row, col)?.value)) return true;
    }
  }
  return false;
}

/** Data range to chart for `selection` (a single cell stands for its table), or null when it holds no numbers. */
export function suggestChartRange(sheet: Worksheet, selection: RangeCoord): RangeCoord | null {
  const range = resolveDataRegion(sheet, selection);
  return hasNumbers(sheet, range) ? range : null;
}

export function rangeToRef(range: RangeCoord): string {
  return formatRangeRef(range.startRow, range.startCol, range.endRow, range.endCol);
}

export type ChartPick = { kind: 'chart'; chart: SheetChart } | { kind: 'range'; range: RangeCoord };

function chartIntersects(chart: SheetChart, selection: RangeCoord): boolean {
  const range = parseRangeRef(chart.dataRange);
  return range !== null && rangesIntersect(range, selection);
}

/**
 * Which chart "send chart" means: the selected chart object, else a chart whose data contains the
 * selection, else a new chart over the selected range (when it holds numbers), else the last chart
 * of the sheet.
 */
export function pickChartSource(sheet: Worksheet, selection: RangeCoord, selectedChartId: string | null): ChartPick | null {
  const selected = selectedChartId ? sheet.charts.find((c) => c.id === selectedChartId) : undefined;
  if (selected) return { kind: 'chart', chart: selected };
  const touching = sheet.charts.find((c) => chartIntersects(c, selection));
  if (touching) return { kind: 'chart', chart: touching };
  const range = suggestChartRange(sheet, selection);
  if (range) return { kind: 'range', range };
  const last = sheet.charts[sheet.charts.length - 1];
  return last ? { kind: 'chart', chart: last } : null;
}

export interface ChartTransferRequest {
  workbook: Workbook;
  sheetIndex: number;
  selection: RangeCoord;
  selectedChartId: string | null;
  /** Kind of a chart built from a plain range. */
  adHocType: ChartType;
}

export interface ChartTransferResult {
  spec: ChartSpec;
  /** Human readable origin, e.g. "Sheet1 (A1:B4)". */
  sourceLabel: string;
  chartId?: string;
  adHoc: boolean;
  /** set when the caps dropped data; the receiver must tell the user (jr-05) */
  truncated?: ChartTruncation;
}

function adHocChart(sheet: Worksheet, range: RangeCoord, type: ChartType): SheetChart {
  const dataRange = rangeToRef(range);
  return { id: 'adhoc', type, title: `${sheet.name} (${dataRange})`, dataRange, x: 0, y: 0, width: 480, height: 300 };
}

/** Null when nothing chartable is selected or the chart has no data. */
export function buildChartTransfer(req: ChartTransferRequest): ChartTransferResult | null {
  const sheet = req.workbook.sheets[req.sheetIndex];
  if (!sheet) return null;
  const pick = pickChartSource(sheet, req.selection, req.selectedChartId);
  if (!pick) return null;
  const chart = pick.kind === 'chart' ? pick.chart : adHocChart(sheet, pick.range, req.adHocType);
  const { spec, truncated } = buildCappedChartSpec(req.workbook, req.sheetIndex, chart);
  if (spec.series.length === 0 || spec.categories.length === 0) return null;
  return {
    spec,
    ...(truncated ? { truncated } : {}),
    sourceLabel: chart.title || `${sheet.name} (${chart.dataRange})`,
    ...(pick.kind === 'chart' ? { chartId: chart.id } : {}),
    adHoc: pick.kind === 'range',
  };
}

/**
 * Hub payload. `ChartSpecLike` (host/workspace-transfer) names the legend flag `showLegend`; the full
 * `ChartSpec` fields (`legend`, `palette`) travel along so a receiver can read either shape.
 */
export function toHubChartTransfer(result: ChartTransferResult): ChartTransfer {
  return {
    spec: { ...result.spec, showLegend: result.spec.legend !== false },
    sourceLabel: result.sourceLabel,
    ...(result.truncated ? { truncated: result.truncated } : {}),
  };
}
