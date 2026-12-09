/**
 * The single chart renderer: ChartSpec -> self-contained SVG string.
 *
 * Used by the slide canvas (inline), the side-sheet live preview, PNG export and document insertion, so a chart
 * looks the same everywhere. PURE (no DOM). Every text node and attribute is escaped; colors are whitelisted.
 */
import { type ChartSpec, DEFAULT_CHART_PALETTE, isCircularKind, normalizeChartSpec, pickChartColor } from './chart-spec';
import { computeValueRange, drawBar, drawColumn, drawLineOrArea } from './chart-svg-cartesian';
import { drawRadial } from './chart-svg-radial';
import { CHART_COLORS, type ChartLayout, ChartScene, type ChartTextNode, textNodeMarkup } from './chart-svg-scene';
import { attrs, clipText, finiteNumber, SVG_FONT_STACK, SVG_NS } from './svg-util';

export type { ChartTextNode } from './chart-svg-scene';

export interface ChartSvgOptions {
  /** Logical chart size (the SVG viewBox is max(180,width) x max(120,height)). */
  width: number;
  height: number;
  /** undefined: embed the Korean-capable font stack; null: no font-family attribute (inherit from the page). */
  fontFamily?: string | null;
  /** Numeric root size in device pixels (rasterization). Omitted: width/height="100%" (inline DOM use). */
  renderWidth?: number;
  renderHeight?: number;
  /** Leave <text> out of the markup (returned in `texts` for the caller to paint with page fonts). */
  omitText?: boolean;
  /** Draw the white rounded frame (default true). */
  frame?: boolean;
}

export interface ChartSvgParts {
  markup: string;
  texts: ChartTextNode[];
  viewWidth: number;
  viewHeight: number;
}

const MIN_WIDTH = 180;
const MIN_HEIGHT = 120;
const MAX_LEGEND_ITEMS = 18;

interface LegendItem {
  name: string;
  color: string;
}

function resolveLayout(spec: ChartSpec, width: number, height: number): ChartLayout {
  const clean = normalizeChartSpec(spec);
  const palette = clean.palette ?? DEFAULT_CHART_PALETTE;
  const categories = clean.categories.length ? clean.categories : ['-'];
  const source = clean.series.length ? clean.series : [{ name: '-', values: [] as number[], color: undefined }];
  const series = source.map((s, idx) => ({
    name: s.name,
    values: categories.map((_c, i) => s.values[i] ?? 0),
    color: pickChartColor(s.color, idx, palette),
  }));
  const legendItems = legendItemsOf(clean, categories, series, palette).length;
  const rows = legendItems ? Math.ceil(legendItems / legendPerRow(width)) : 0;
  const legendH = clean.legend !== false ? 24 + Math.max(0, rows - 1) * 14 : 8;
  const titleOffset = clean.title ? 28 : 10;
  const padL = 42;
  const padR = 16;
  return {
    width,
    height,
    titleOffset,
    legendH,
    padL,
    padR,
    plotW: Math.max(40, width - padL - padR),
    plotH: Math.max(40, height - titleOffset - legendH - 24),
    plotTop: titleOffset + 6,
    categories,
    series,
    palette,
    spec: clean,
  };
}

function legendPerRow(width: number): number {
  return Math.max(1, Math.floor((width - 24) / 64));
}

function legendItemsOf(spec: ChartSpec, categories: string[], series: ChartLayout['series'], palette: readonly string[]): LegendItem[] {
  const items: LegendItem[] = isCircularKind(spec.kind)
    ? categories.map((name, i) => ({ name, color: pickChartColor(undefined, i, palette) }))
    : series.map((s) => ({ name: s.name, color: s.color }));
  return items.slice(0, MAX_LEGEND_ITEMS);
}

function drawLegend(scene: ChartScene, layout: ChartLayout): void {
  if (layout.spec.legend === false) return;
  const items = legendItemsOf(layout.spec, layout.categories, layout.series, layout.palette);
  if (!items.length) return;
  const perRow = legendPerRow(layout.width);
  const rows = Math.ceil(items.length / perRow);
  const slotW = Math.min(110, (layout.width - 24) / Math.max(1, Math.min(items.length, perRow)));
  items.forEach((item, i) => {
    const row = Math.floor(i / perRow);
    const inRow = Math.min(perRow, items.length - row * perRow);
    const lx = (layout.width - slotW * inRow) / 2 + (i % perRow) * slotW;
    const ly = layout.height - 14 - (rows - 1 - row) * 14;
    scene.rect(lx, ly - 7, 9, 9, item.color, { rx: 2 });
    scene.text(lx + 13, ly + 1, 'start', 10, CHART_COLORS.legendText, clipText(item.name, 10));
  });
}

function drawBody(scene: ChartScene, layout: ChartLayout): void {
  const kind = layout.spec.kind;
  if (isCircularKind(kind)) {
    drawRadial(scene, layout, kind === 'doughnut');
    return;
  }
  const range = computeValueRange(layout.series);
  if (kind === 'bar') drawBar(scene, layout, range);
  else if (kind === 'line' || kind === 'area') drawLineOrArea(scene, layout, range, kind === 'area');
  else drawColumn(scene, layout, range);
}

export function buildChartSvgParts(spec: ChartSpec, options: ChartSvgOptions): ChartSvgParts {
  const width = Math.max(MIN_WIDTH, finiteNumber(options.width, 480));
  const height = Math.max(MIN_HEIGHT, finiteNumber(options.height, 300));
  const layout = resolveLayout(spec, width, height);
  const scene = new ChartScene();
  if (options.frame !== false) {
    scene.rect(0.5, 0.5, width - 1, height - 1, CHART_COLORS.white, { rx: 6, stroke: CHART_COLORS.grid });
  }
  if (layout.spec.title) scene.text(width / 2, 20, 'middle', 13, CHART_COLORS.title, layout.spec.title, 700);
  drawBody(scene, layout);
  drawLegend(scene, layout);

  const fontFamily = options.fontFamily === null ? undefined : (options.fontFamily ?? SVG_FONT_STACK);
  const root = attrs({
    xmlns: SVG_NS,
    viewBox: `0 0 ${width} ${height}`,
    width: options.renderWidth !== undefined ? Math.max(1, Math.ceil(options.renderWidth)) : '100%',
    height: options.renderHeight !== undefined ? Math.max(1, Math.ceil(options.renderHeight)) : '100%',
    'font-family': fontFamily,
  });
  const body = scene.shapes.join('') + (options.omitText ? '' : scene.texts.map(textNodeMarkup).join(''));
  return { markup: `<svg${root}>${body}</svg>`, texts: scene.texts, viewWidth: width, viewHeight: height };
}

export function buildChartSvgMarkup(spec: ChartSpec, options: ChartSvgOptions): string {
  return buildChartSvgParts(spec, options).markup;
}
