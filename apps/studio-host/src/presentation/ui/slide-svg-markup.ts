/**
 * PURE SVG string builders for slide shapes and charts. The DOM canvas (parses these strings once) and the PNG
 * rasterizer (draws them as images) share this single source of truth, so exports look like the screen.
 *
 * `size` (device pixels) switches the root from width/height="100%" (inline DOM use) to numeric dimensions
 * (required by SVG-as-<img> decoding in Firefox/WebKit and sharp at the target size).
 */
import { type ChartSvgParts, buildChartSvgParts } from '../../charts/chart-svg-markup';
import { slideChartToSpec } from '../../charts/chart-spec';
import { attrs, finiteNumber, num, safeColor, safeId, SVG_NS } from '../../charts/svg-util';
import type { ChartElement, ShapeElement } from '../model/slide-model';

export interface SvgRenderSize {
  w: number;
  h: number;
}

const DEFAULT_STROKE = '#2563EB';
const FALLBACK_FILL = '#94A3B8';

function rootTag(viewW: number, viewH: number, size: SvgRenderSize | undefined, extra: Record<string, string | number | undefined> = {}): string {
  return `<svg${attrs({
    xmlns: SVG_NS,
    viewBox: `0 0 ${num(viewW)} ${num(viewH)}`,
    width: size ? Math.max(1, Math.ceil(size.w)) : '100%',
    height: size ? Math.max(1, Math.ceil(size.h)) : '100%',
    ...extra,
  })}>`;
}

type Pt = [number, number];

function polygon(points: Pt[], common: Record<string, string | number>): string {
  const list = points.map(([x, y]) => `${num(x)},${num(y)}`).join(' ');
  return `<polygon${attrs({ points: list, ...common })}/>`;
}

interface Box {
  w: number;
  h: number;
  pad: number;
  iw: number;
  ih: number;
}

function starPoints(box: Box): Pt[] {
  const cx = box.w / 2;
  const cy = box.h / 2;
  const pts: Pt[] = [];
  for (let i = 0; i < 10; i += 1) {
    const ang = -Math.PI / 2 + (i * Math.PI) / 5;
    const rx = (i % 2 === 0 ? 0.5 : 0.22) * box.iw;
    const ry = (i % 2 === 0 ? 0.5 : 0.22) * box.ih;
    pts.push([Math.round((cx + Math.cos(ang) * rx) * 10) / 10, Math.round((cy + Math.sin(ang) * ry) * 10) / 10]);
  }
  return pts;
}

function arrowPoints(preset: ShapeElement['preset'], box: Box): Pt[] | null {
  const { w, h, pad, iw, ih } = box;
  if (preset === 'rightArrow') {
    const hx = w - pad - iw * 0.34;
    return [[pad, h * 0.28], [hx, h * 0.28], [hx, pad], [w - pad, h / 2], [hx, h - pad], [hx, h * 0.72], [pad, h * 0.72]];
  }
  if (preset === 'leftArrow') {
    const hx = pad + iw * 0.34;
    return [[pad, h / 2], [hx, pad], [hx, h * 0.28], [w - pad, h * 0.28], [w - pad, h * 0.72], [hx, h * 0.72], [hx, h - pad]];
  }
  if (preset === 'upArrow') {
    const hy = pad + ih * 0.36;
    return [[w / 2, pad], [w - pad, hy], [w * 0.7, hy], [w * 0.7, h - pad], [w * 0.3, h - pad], [w * 0.3, hy], [pad, hy]];
  }
  if (preset === 'downArrow') {
    const hy = h - pad - ih * 0.36;
    return [[w * 0.3, pad], [w * 0.7, pad], [w * 0.7, hy], [w - pad, hy], [w / 2, h - pad], [pad, hy], [w * 0.3, hy]];
  }
  return null;
}

function calloutPath(box: Box): string {
  const { w, h, pad, ih } = box;
  const by = h - pad - ih * 0.22;
  const f = num;
  return `M${f(pad + 10)},${f(pad)} H${f(w - pad - 10)} Q${f(w - pad)},${f(pad)} ${f(w - pad)},${f(pad + 10)} V${f(by - 10)} Q${f(w - pad)},${f(by)} ${f(w - pad - 10)},${f(by)} H${f(w * 0.42)} L${f(w * 0.25)},${f(h - pad)} L${f(w * 0.28)},${f(by)} H${f(pad + 10)} Q${f(pad)},${f(by)} ${f(pad)},${f(by - 10)} V${f(pad + 10)} Q${f(pad)},${f(pad)} ${f(pad + 10)},${f(pad)} Z`;
}

function closedShape(preset: ShapeElement['preset'], box: Box, common: Record<string, string | number>): string {
  const { w, h, pad, iw, ih } = box;
  if (preset === 'ellipse') return `<ellipse${attrs({ cx: w / 2, cy: h / 2, rx: iw / 2, ry: ih / 2, ...common })}/>`;
  if (preset === 'roundRect') {
    const r = Math.min(18, iw / 5, ih / 5);
    return `<rect${attrs({ x: pad, y: pad, width: iw, height: ih, rx: r, ry: r, ...common })}/>`;
  }
  if (preset === 'triangle') return polygon([[w / 2, pad], [w - pad, h - pad], [pad, h - pad]], common);
  if (preset === 'diamond') return polygon([[w / 2, pad], [w - pad, h / 2], [w / 2, h - pad], [pad, h / 2]], common);
  if (preset === 'star5') return polygon(starPoints(box), common);
  if (preset === 'callout') return `<path${attrs({ d: calloutPath(box), ...common })}/>`;
  const arrow = arrowPoints(preset, box);
  if (arrow) return polygon(arrow, common);
  return `<rect${attrs({ x: pad, y: pad, width: iw, height: ih, ...common })}/>`;
}

function gradientDefs(el: ShapeElement, gradId: string): string {
  if (!el.fillGradient) return '';
  const from = safeColor(el.fillGradient.from, FALLBACK_FILL);
  const to = safeColor(el.fillGradient.to, FALLBACK_FILL);
  return `<linearGradient${attrs({ id: gradId, x1: '0%', y1: '0%', x2: '100%', y2: '100%' })}><stop offset="0%" stop-color="${from}"/><stop offset="100%" stop-color="${to}"/></linearGradient>`;
}

/** Geometry is identical to the original DOM builder (viewBox max(16,w) x max(12,h), preserveAspectRatio none). */
export function buildShapeSvgMarkup(el: ShapeElement, uid: string, size?: SvgRenderSize): string {
  const w = Math.max(16, finiteNumber(el.w, 16));
  const h = Math.max(12, finiteNumber(el.h, 12));
  const root = rootTag(w, h, size, { preserveAspectRatio: 'none' });
  const id = safeId(uid);
  const stroke = safeColor(el.stroke, DEFAULT_STROKE);
  const strokeWidth = finiteNumber(el.strokeWidth) > 0 ? el.strokeWidth : 0;

  if (el.preset === 'arrowLine') {
    const markerId = `arr-${id}`;
    const marker = `<marker${attrs({ id: markerId, markerWidth: 8, markerHeight: 8, refX: 6, refY: 4, orient: 'auto' })}><path d="M0,1 L7,4 L0,7 Z" fill="${stroke}"/></marker>`;
    const line = `<line${attrs({ x1: 2, y1: h / 2, x2: Math.max(6, w - 4), y2: h / 2, stroke, 'stroke-width': Math.max(2, strokeWidth), 'marker-end': `url(#${markerId})` })}/>`;
    return `${root}<defs>${marker}</defs>${line}</svg>`;
  }
  if (el.preset === 'line') {
    const line = `<line${attrs({ x1: 2, y1: h / 2, x2: w - 2, y2: h / 2, stroke, 'stroke-width': Math.max(2, strokeWidth) })}/>`;
    return `${root}<defs></defs>${line}</svg>`;
  }

  const gradId = `g-${id}`;
  const defs = gradientDefs(el, gradId);
  const fill = el.fillGradient ? `url(#${gradId})` : el.fill === 'none' ? 'none' : safeColor(el.fill, FALLBACK_FILL);
  const hasStroke = el.stroke && el.stroke !== 'none' && strokeWidth > 0;
  const pad = Math.max(1, strokeWidth / 2);
  const box: Box = { w, h, pad, iw: Math.max(4, w - pad * 2), ih: Math.max(4, h - pad * 2) };
  const common = { fill, stroke: hasStroke ? stroke : 'none', 'stroke-width': strokeWidth };
  return `${root}<defs>${defs}</defs>${closedShape(el.preset, box, common)}</svg>`;
}

/** Chart element -> SVG, optionally with text left out (so the rasterizer can paint it with page fonts). */
export function buildChartElementSvgParts(el: ChartElement, size?: SvgRenderSize, omitText = false): ChartSvgParts {
  return buildChartSvgParts(slideChartToSpec(el), {
    width: el.w,
    height: el.h,
    renderWidth: size?.w,
    renderHeight: size?.h,
    omitText,
    // Inline DOM use inherits the page font (like the legacy renderer); numeric (raster) use embeds the stack.
    fontFamily: size ? undefined : null,
  });
}

export function buildChartElementSvgMarkup(el: ChartElement, size?: SvgRenderSize): string {
  return buildChartElementSvgParts(el, size, false).markup;
}
