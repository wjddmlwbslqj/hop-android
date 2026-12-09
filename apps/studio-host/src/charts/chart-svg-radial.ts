/** Pie and doughnut bodies. Slice geometry (start angle, radius factor, white separators) matches the legacy pie. */
import { CHART_COLORS, type ChartLayout, type ChartScene } from './chart-svg-scene';
import { pickChartColor } from './chart-spec';
import { num } from './svg-util';

const FULL_TURN = Math.PI * 2;

function polar(cx: number, cy: number, r: number, angle: number): [number, number] {
  return [cx + Math.cos(angle) * r, cy + Math.sin(angle) * r];
}

function slicePath(cx: number, cy: number, outer: number, inner: number, start: number, end: number): string {
  const large = end - start > Math.PI ? 1 : 0;
  const [x1, y1] = polar(cx, cy, outer, start);
  const [x2, y2] = polar(cx, cy, outer, end);
  if (inner <= 0) {
    return `M${num(cx)},${num(cy)} L${num(x1)},${num(y1)} A${num(outer)},${num(outer)} 0 ${large},1 ${num(x2)},${num(y2)} Z`;
  }
  const [ix1, iy1] = polar(cx, cy, inner, end);
  const [ix2, iy2] = polar(cx, cy, inner, start);
  return `M${num(x1)},${num(y1)} A${num(outer)},${num(outer)} 0 ${large},1 ${num(x2)},${num(y2)} L${num(ix1)},${num(iy1)} A${num(inner)},${num(inner)} 0 ${large},0 ${num(ix2)},${num(iy2)} Z`;
}

export function drawRadial(scene: ChartScene, layout: ChartLayout, doughnut: boolean): void {
  const { width, plotW, plotH, plotTop, palette } = layout;
  const values = (layout.series[0]?.values ?? []).map((v) => Math.max(0, v));
  const total = values.reduce((a, b) => a + b, 0);
  const cx = width / 2;
  const cy = plotTop + plotH / 2;
  const radius = Math.max(20, Math.min(plotW, plotH) * 0.42);
  const inner = doughnut ? radius * 0.55 : 0;
  if (total <= 0) {
    scene.circle(cx, cy, radius, 'none', { stroke: CHART_COLORS.grid, 'stroke-width': 1.5 });
    if (inner > 0) scene.circle(cx, cy, inner, 'none', { stroke: CHART_COLORS.grid, 'stroke-width': 1.5 });
    return;
  }
  const nonZero = values.filter((v) => v > 0).length;
  if (nonZero === 1) {
    // A single 360 degree arc has identical start and end points and would render nothing.
    const idx = values.findIndex((v) => v > 0);
    const color = pickChartColor(undefined, idx, palette);
    if (inner > 0) {
      scene.circle(cx, cy, (radius + inner) / 2, 'none', { stroke: color, 'stroke-width': radius - inner });
    } else {
      scene.circle(cx, cy, radius, color, { stroke: CHART_COLORS.white, 'stroke-width': 1.5 });
    }
    return;
  }
  let angle = -Math.PI / 2;
  values.forEach((v, idx) => {
    if (v <= 0) return;
    const slice = (v / total) * FULL_TURN;
    scene.path(slicePath(cx, cy, radius, inner, angle, angle + slice), pickChartColor(undefined, idx, palette), {
      stroke: CHART_COLORS.white,
      'stroke-width': 1.5,
    });
    angle += slice;
  });
}
