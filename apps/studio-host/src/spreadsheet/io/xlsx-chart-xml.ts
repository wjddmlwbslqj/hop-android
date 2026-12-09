import { buildChartSpaceXml } from '../../core/ooxml/chart-write';
import type { ChartPartCategories, ChartPartModel, ChartPartSeries } from '../../core/ooxml/chart-types';
import { formatQualifiedRef, type SheetRangeRef } from '../engine/chart-refs';
import { CHART_SOURCE_COLORS, type ResolvedChart } from '../engine/chart-source';
import type { ChartSpec } from '../engine/workbook-model';

/**
 * `ChartSpec` + resolved cell data -> `xl/charts/chartN.xml`.
 *
 * Series, names and categories are written as `c:numRef`/`c:strRef` with `c:f` formulas plus
 * `c:numCache`/`c:strCache`, so Excel keeps the chart linked to the cells. Parts without a usable
 * range (series from a deleted sheet, imported literal data) fall back to `c:numLit`/`c:strLit`.
 */

const SHEET_CHART_FONT_PT = 10;
const EXCEL_CHART_BORDER = '#D9D9D9';

function refText(ref: SheetRangeRef | undefined, sheetNames: readonly string[]): string | undefined {
  const name = ref ? sheetNames[ref.sheetIndex] : undefined;
  return ref && name !== undefined ? formatQualifiedRef(name, ref.range) : undefined;
}

function toPartCategories(resolved: ResolvedChart, sheetNames: readonly string[]): ChartPartCategories | null {
  const cats = resolved.categories;
  if (!cats) return null;
  return {
    labels: cats.labels,
    numbers: cats.numbers,
    ref: refText(cats.ref, sheetNames),
    formatCode: cats.formatCode,
  };
}

function toPartSeries(resolved: ResolvedChart, sheetNames: readonly string[], limit: number): ChartPartSeries[] {
  return resolved.series.slice(0, limit).map((series) => ({
    name: series.name,
    nameRef: refText(series.nameRef, sheetNames),
    color: series.color,
    values: series.values,
    valueRef: refText(series.valueRef, sheetNames),
    formatCode: series.formatCode,
  }));
}

export function sheetChartToPartModel(spec: ChartSpec, resolved: ResolvedChart, sheetNames: readonly string[]): ChartPartModel {
  const circular = spec.type === 'pie' || spec.type === 'doughnut';
  const categories = toPartCategories(resolved, sheetNames);
  const pointCount = Math.max(categories?.labels.length ?? 0, resolved.series[0]?.values.length ?? 0);
  return {
    kind: spec.type,
    title: spec.title,
    showLegend: spec.showLegend ?? true,
    categories,
    series: toPartSeries(resolved, sheetNames, circular ? 1 : resolved.series.length),
    pointColors: circular
      ? Array.from({ length: pointCount }, (_unused, i) => CHART_SOURCE_COLORS[i % CHART_SOURCE_COLORS.length])
      : undefined,
    style: { fontSizePt: SHEET_CHART_FONT_PT, areaLine: EXCEL_CHART_BORDER },
  };
}

export function buildXlsxChartXml(spec: ChartSpec, resolved: ResolvedChart, sheetNames: readonly string[]): string {
  return buildChartSpaceXml(sheetChartToPartModel(spec, resolved, sheetNames));
}
