/**
 * Axis based chart bodies (column, bar, line, area). Bar/point geometry follows the original slide chart renderer;
 * the value axis now snaps to "nice" ticks (1/2/5 x 10^k, at most 5 intervals) and negative values get a zero baseline.
 */
import { CHART_COLORS, type ChartLayout, type ChartScene, points } from './chart-svg-scene';
import { clipText } from './svg-util';

export interface ValueRange {
  min: number;
  max: number;
  span: number;
  /** Number of gridline intervals between `min` and `max` (ticks are `intervals + 1`). */
  intervals: number;
}

const MAX_INTERVALS = 5;
const NICE_MULTIPLIERS = [1, 2, 5];

/** Smallest "nice" step (1, 2 or 5 x 10^k) that covers [rawMin, rawMax] in at most MAX_INTERVALS intervals. */
function niceStep(rawMin: number, rawMax: number): number {
  const exponent = Math.floor(Math.log10(Math.max(1e-12, rawMax - rawMin) / MAX_INTERVALS));
  for (let e = exponent; e <= exponent + 2; e += 1) {
    for (const m of NICE_MULTIPLIERS) {
      const step = m * 10 ** e;
      if (Math.ceil(rawMax / step - 1e-9) - Math.floor(rawMin / step + 1e-9) <= MAX_INTERVALS) return step;
    }
  }
  return rawMax - rawMin;
}

export function computeValueRange(series: ChartLayout['series']): ValueRange {
  let rawMax = 0;
  let rawMin = 0;
  for (const s of series) {
    for (const v of s.values) {
      if (v > rawMax) rawMax = v;
      if (v < rawMin) rawMin = v;
    }
  }
  if (rawMax <= 0 && rawMin >= 0) return { min: 0, max: 1, span: 1, intervals: 4 };
  const step = niceStep(rawMin, rawMax);
  const min = rawMin < 0 ? Math.floor(rawMin / step + 1e-9) * step : 0;
  const max = rawMax > 0 ? Math.ceil(rawMax / step - 1e-9) * step : 0;
  return { min, max, span: max - min, intervals: Math.max(1, Math.round((max - min) / step)) };
}

function trimFixed(value: number, digits: number): string {
  return String(Number(value.toFixed(digits)));
}

export function formatTick(value: number, span: number): string {
  if (Math.abs(value) >= 1e6) return `${trimFixed(value / 1e6, 1)}M`;
  if (span >= 8) return String(Math.round(value));
  return trimFixed(value, span >= 2 ? 1 : span >= 0.2 ? 2 : 3);
}

/** Show every n-th category label so neighbouring labels do not overlap (n = 1 for normal decks). */
function labelStride(categories: string[], stepPx: number): number {
  const longest = categories.reduce((max, c) => Math.max(max, Math.min(8, Array.from(c).length)), 1);
  return Math.max(1, Math.ceil((longest * 6.5) / Math.max(1, stepPx)));
}

function drawValueGridHorizontal(scene: ChartScene, layout: ChartLayout, range: ValueRange): void {
  const { padL, plotW, plotH, plotTop } = layout;
  for (let i = 0; i <= range.intervals; i += 1) {
    const gy = plotTop + (plotH * i) / range.intervals;
    scene.line(padL, gy, padL + plotW, gy, CHART_COLORS.grid);
    scene.text(padL - 6, gy + 3, 'end', 9, CHART_COLORS.tickText, formatTick(range.max - (range.span * i) / range.intervals, range.span));
  }
  if (range.min < 0) {
    const y0 = plotTop + plotH * (range.max / range.span);
    scene.line(padL, y0, padL + plotW, y0, CHART_COLORS.zeroLine);
  }
}

function drawCategoryLabels(scene: ChartScene, layout: ChartLayout, stepW: number): void {
  const stride = labelStride(layout.categories, stepW);
  layout.categories.forEach((cat, cIdx) => {
    if (cIdx % stride !== 0) return;
    scene.text(layout.padL + cIdx * stepW + stepW / 2, layout.plotTop + layout.plotH + 14, 'middle', 10, CHART_COLORS.axisText, clipText(cat, 8));
  });
}

export function drawColumn(scene: ChartScene, layout: ChartLayout, range: ValueRange): void {
  const { padL, plotW, plotH, plotTop, categories, series } = layout;
  drawValueGridHorizontal(scene, layout, range);
  const stepW = plotW / categories.length;
  const barW = Math.max(6, Math.min(26, (stepW * 0.72) / series.length));
  const y0 = plotTop + plotH * (range.max / range.span);
  categories.forEach((_cat, cIdx) => {
    const startX = padL + cIdx * stepW + (stepW - series.length * barW) / 2;
    series.forEach((s, sIdx) => {
      const v = s.values[cIdx] ?? 0;
      const h = (Math.abs(v) / range.span) * plotH;
      if (h < 0.01) return;
      scene.rect(startX + sIdx * barW, v >= 0 ? y0 - h : y0, Math.max(3, barW - 2), h, s.color, { rx: 2 });
    });
  });
  drawCategoryLabels(scene, layout, stepW);
}

export function drawBar(scene: ChartScene, layout: ChartLayout, range: ValueRange): void {
  const { padL, plotW, plotH, plotTop, categories, series } = layout;
  for (let i = 0; i <= range.intervals; i += 1) {
    const gx = padL + (plotW * i) / range.intervals;
    scene.line(gx, plotTop, gx, plotTop + plotH, CHART_COLORS.grid);
    scene.text(gx, plotTop + plotH + 12, 'middle', 9, CHART_COLORS.tickText, formatTick(range.min + (range.span * i) / range.intervals, range.span));
  }
  const x0 = padL + plotW * (-range.min / range.span);
  if (range.min < 0) scene.line(x0, plotTop, x0, plotTop + plotH, CHART_COLORS.zeroLine);
  const groupH = plotH / categories.length;
  const barH = Math.max(5, Math.min(18, (groupH * 0.72) / series.length));
  const stride = Math.max(1, Math.ceil(12 / Math.max(1, groupH)));
  categories.forEach((cat, cIdx) => {
    const gy = plotTop + cIdx * groupH;
    if (cIdx % stride === 0) scene.text(padL - 6, gy + groupH / 2 + 4, 'end', 10, CHART_COLORS.axisText, clipText(cat, 8));
    series.forEach((s, sIdx) => {
      const v = s.values[cIdx] ?? 0;
      const w = (Math.abs(v) / range.span) * plotW;
      if (w < 0.01) return;
      scene.rect(v >= 0 ? x0 : x0 - w, gy + (groupH - series.length * barH) / 2 + sIdx * barH, w, Math.max(2, barH - 2), s.color, { rx: 2 });
    });
  });
}

export function drawLineOrArea(scene: ChartScene, layout: ChartLayout, range: ValueRange, area: boolean): void {
  const { padL, plotW, plotH, plotTop, categories, series } = layout;
  drawValueGridHorizontal(scene, layout, range);
  const stepW = plotW / categories.length;
  const y0 = plotTop + plotH * (range.max / range.span);
  series.forEach((s) => {
    const pts: Array<[number, number]> = categories.map((_cat, cIdx) => [
      padL + cIdx * stepW + stepW / 2,
      plotTop + plotH - (((s.values[cIdx] ?? 0) - range.min) / range.span) * plotH,
    ]);
    if (area && pts.length > 0) {
      const first = pts[0];
      const last = pts[pts.length - 1];
      scene.polygon(points([[first[0], y0], ...pts, [last[0], y0]]), s.color, { 'fill-opacity': 0.2 });
    }
    if (!area) pts.forEach(([px, py]) => scene.circle(px, py, 4, s.color, { stroke: '#FFFFFF', 'stroke-width': 1.5 }));
    scene.polyline(points(pts), s.color, { 'stroke-width': 2.5 });
  });
  drawCategoryLabels(scene, layout, stepW);
}
