/**
 * Chart-only graphics (PURE): a document chart picture carries a `kind: 'chart'` GraphicSpec whose single element is the
 * normalized `ChartSpec`. Also adapts the hub's structural `ChartSpecLike` to the real `ChartSpec`.
 */
import {
  isChartKind,
  normalizeChartSpec,
  parseChartSpecJson,
  type ChartSpec,
} from '../../charts/chart-spec';
import type { GraphicSpec } from '../../host/graphic-spec/graphic-spec-codec';
import type { ChartSpecLike } from '../../host/workspace-transfer';

/** Logical size (and so the aspect) of a chart picture; the side sheet previews the same 640 x 380. */
export const CHART_CANVAS = { w: 640, h: 380 } as const;
export const CHART_RATIO_LABEL = 'chart';

/** Hub payloads are plain JSON from another workspace: validate, clip and fill like any other chart spec. */
export function chartLikeToSpec(like: ChartSpecLike): ChartSpec | null {
  if (!like || typeof like !== 'object' || !isChartKind(like.kind)) return null;
  return parseChartSpecJson(JSON.stringify({
    kind: like.kind,
    title: like.title,
    categories: like.categories,
    series: like.series,
    legend: like.showLegend !== false,
  }));
}

/** A chart is only worth inserting with at least one category and one series. */
export function hasChartData(spec: ChartSpec): boolean {
  return spec.categories.length > 0 && spec.series.length > 0;
}

export function chartToGraphicSpec(spec: ChartSpec): GraphicSpec {
  return {
    v: 1,
    kind: 'chart',
    canvas: { w: CHART_CANVAS.w, h: CHART_CANVAS.h, ratio: CHART_RATIO_LABEL },
    elements: [normalizeChartSpec(spec)],
    createdBy: 'hop',
  };
}

/** The chart of a chart-only carrier; null for diagrams, empty or damaged specs. */
export function graphicSpecToChart(spec: GraphicSpec): ChartSpec | null {
  if (spec.kind !== 'chart' || spec.elements.length !== 1) return null;
  const chart = parseChartSpecJson(JSON.stringify(spec.elements[0]));
  return chart && hasChartData(chart) ? chart : null;
}
