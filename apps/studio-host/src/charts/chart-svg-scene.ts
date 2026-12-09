/**
 * Intermediate representation used by the chart SVG builders: shapes are serialized immediately (escaped),
 * text is kept structured so a rasterizer can paint it with page fonts (SVG-as-<img> cannot see @font-face fonts).
 */
import type { ChartSpec } from './chart-spec';
import { attrs, escapeXml, num } from './svg-util';

export interface ChartTextNode {
  x: number;
  y: number;
  anchor: 'start' | 'middle' | 'end';
  size: number;
  weight: 400 | 700;
  fill: string;
  text: string;
}

export interface ResolvedSeries {
  name: string;
  values: number[];
  color: string;
}

export interface ChartLayout {
  width: number;
  height: number;
  titleOffset: number;
  legendH: number;
  padL: number;
  padR: number;
  plotW: number;
  plotH: number;
  plotTop: number;
  categories: string[];
  series: ResolvedSeries[];
  palette: readonly string[];
  spec: ChartSpec;
}

export const CHART_COLORS = {
  grid: '#E2E8F0',
  axisText: '#475569',
  tickText: '#64748B',
  title: '#0F172A',
  legendText: '#334155',
  white: '#FFFFFF',
  zeroLine: '#94A3B8',
} as const;

export class ChartScene {
  readonly shapes: string[] = [];
  readonly texts: ChartTextNode[] = [];

  line(x1: number, y1: number, x2: number, y2: number, stroke: string, extra: Record<string, string | number> = {}): void {
    this.shapes.push(`<line${attrs({ x1, y1, x2, y2, stroke, ...extra })}/>`);
  }

  rect(x: number, y: number, width: number, height: number, fill: string, extra: Record<string, string | number> = {}): void {
    this.shapes.push(`<rect${attrs({ x, y, width, height, fill, ...extra })}/>`);
  }

  circle(cx: number, cy: number, r: number, fill: string, extra: Record<string, string | number> = {}): void {
    this.shapes.push(`<circle${attrs({ cx, cy, r, fill, ...extra })}/>`);
  }

  path(d: string, fill: string, extra: Record<string, string | number> = {}): void {
    this.shapes.push(`<path${attrs({ d, fill, ...extra })}/>`);
  }

  polygon(points: string, fill: string, extra: Record<string, string | number> = {}): void {
    this.shapes.push(`<polygon${attrs({ points, fill, ...extra })}/>`);
  }

  polyline(points: string, stroke: string, extra: Record<string, string | number> = {}): void {
    this.shapes.push(`<polyline${attrs({ points, fill: 'none', stroke, ...extra })}/>`);
  }

  text(x: number, y: number, anchor: ChartTextNode['anchor'], size: number, fill: string, text: string, weight: 400 | 700 = 400): void {
    if (!text) return;
    this.texts.push({ x, y, anchor, size, weight, fill, text });
  }
}

/** Serializes one text node as SVG (used when the caller does not paint text itself). */
export function textNodeMarkup(node: ChartTextNode): string {
  const extra = node.weight === 700 ? { 'font-weight': '700' } : {};
  return `<text${attrs({ x: node.x, y: node.y, 'text-anchor': node.anchor === 'start' ? undefined : node.anchor, fill: node.fill, 'font-size': node.size, ...extra })}>${escapeXml(node.text)}</text>`;
}

export function points(list: Array<[number, number]>): string {
  return list.map(([x, y]) => `${num(x)},${num(y)}`).join(' ');
}
