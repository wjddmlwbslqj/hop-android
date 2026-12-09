import { buildChartSpaceXml } from '../../core/ooxml/chart-write';
import { t } from '../../hop-i18n';
import { parseChartSpaceXml } from '../../core/ooxml/chart-read';
import {
  CHART_PART_PALETTE,
  type ChartPartKind,
  type ChartPartModel,
  type ChartPartSeries,
  type ParsedChartSeries,
} from '../../core/ooxml/chart-types';
import type { ChartElement, SlideChartSeries } from '../model/slide-model';

/**
 * Slide chart <-> DrawingML chart part (`ppt/charts/chartN.xml`).
 *
 * The part is deliberately self-contained: categories/values are `c:strLit`/`c:numLit` and there is
 * no `c:externalData`/embedded workbook. PowerPoint opens such charts (only "Edit Data" is greyed out).
 * Element order follows the ECMA-376 CT_* sequences (see `core/ooxml/chart-write.ts`).
 */

const fallbackCategory = (): string => t('hop.brandingLeaks.chartCategoryFallback', { n: 1 });
const fallbackSeries = (idx = 0): string => t('hop.brandingLeaks.chartSeriesFallback', { n: idx + 1 });
const SLIDE_CHART_FONT_PT = 12;

function numeric(value: number | undefined): number {
  return typeof value === 'number' && Number.isFinite(value) ? value : 0;
}

/** Normalise a slide chart into the neutral model: padded/truncated to the category count, no gaps. */
export function slideChartToPartModel(chart: ChartElement): ChartPartModel {
  const labels = chart.categories.length ? chart.categories : [fallbackCategory()];
  const source: SlideChartSeries[] = chart.series.length
    ? chart.series
    : [{ name: fallbackSeries(), color: CHART_PART_PALETTE[0], values: [] }];
  // Pie / doughnut slide charts show (and PowerPoint should draw) the first series only, exactly like the HOP renderer.
  const visible = chart.chartType === 'pie' || chart.chartType === 'doughnut' ? source.slice(0, 1) : source;
  const series: ChartPartSeries[] = visible.map((s, idx) => ({
    name: s.name,
    color: s.color || CHART_PART_PALETTE[idx % CHART_PART_PALETTE.length],
    values: labels.map((_label, pIdx) => numeric(s.values[pIdx])),
  }));
  return {
    kind: chart.chartType,
    title: chart.title,
    showLegend: chart.showLegend,
    categories: { labels },
    series,
    ...(chart.grouping && chart.grouping !== 'clustered' ? { grouping: chart.grouping } : {}),
    ...(chart.gapWidth !== undefined ? { gapWidth: chart.gapWidth } : {}),
    ...(chart.overlap !== undefined ? { overlap: chart.overlap } : {}),
    style: { fontSizePt: SLIDE_CHART_FONT_PT },
  };
}

export function buildChartXml(chart: ChartElement): string {
  return buildChartSpaceXml(slideChartToPartModel(chart));
}

/** Why a chart part was not imported one-to-one (see `ChartApproximation`). */
export interface ChartImportNote {
  reason: 'unsupported-kind' | 'combo';
  /** Local names of the chart groups of the part, e.g. `['radarChart']`. */
  groups: string[];
}

export interface ParsedSlideChart
  extends Pick<ChartElement, 'chartType' | 'title' | 'categories' | 'series' | 'showLegend' | 'grouping' | 'gapWidth' | 'overlap'> {
  /** Present when the chart had to be mapped onto the closest kind (data intact, look different). */
  approximated?: ChartImportNote;
}

function toSeries(list: ParsedChartSeries[]): SlideChartSeries[] {
  return list.map((s, idx) => ({
    name: s.name.trim() || fallbackSeries(idx),
    color: s.color ?? CHART_PART_PALETTE[idx % CHART_PART_PALETTE.length],
    values: s.values.map((value) => (typeof value === 'number' ? value : 0)),
  }));
}

/**
 * A `c:chartSpace` as a slide chart. Charts the six slide kinds cannot draw (radar, scatter, bubble, stock, surface and
 * combo charts) come back as the closest kind WITH their data and an `approximated` note, so the caller can tell the
 * user; a part without any readable series gives null (the caller skips it and says so).
 */
export function parseChartXml(rawXml: string): ParsedSlideChart | null {
  const parsed = parseChartSpaceXml(rawXml);
  const approx = parsed.approximation;
  const kind: ChartPartKind | null = parsed.kind ?? approx?.kind ?? null;
  const list = approx?.series ?? parsed.series;
  // a supported kind without series is an empty chart (kept as such); an unsupported kind without data has nothing to keep
  if (kind === null || (list.length === 0 && parsed.kind === null)) return null;
  const categories = list.find((s) => s.categories.length > 0)?.categories ?? [];
  return {
    chartType: kind,
    title: parsed.title,
    categories: categories.length ? categories : [fallbackCategory()],
    series: list.length ? toSeries(list) : [{ name: fallbackSeries(), color: CHART_PART_PALETTE[0], values: [0] }],
    showLegend: parsed.hasLegend,
    ...(parsed.grouping ? { grouping: parsed.grouping } : {}),
    ...(parsed.gapWidth !== undefined ? { gapWidth: parsed.gapWidth } : {}),
    ...(parsed.overlap !== undefined ? { overlap: parsed.overlap } : {}),
    ...(approx ? { approximated: { reason: approx.reason, groups: approx.groups } } : {}),
  };
}
