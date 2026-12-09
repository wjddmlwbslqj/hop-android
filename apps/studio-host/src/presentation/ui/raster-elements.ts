/**
 * Browser-only canvas painters for slide elements. Everything is drawn at the element's slide-point position; the
 * caller has already applied the slide->pixel scale, rotation about the element center and group opacity/shadow.
 */
import type { ChartSvgParts } from '../../charts/chart-svg-markup';
import type { ChartElement, ImageElement, ShapeElement, TableElement, TextElement } from '../model/slide-model';
import type { SlideTheme } from '../model/themes';
import { type BaseFont, type CanvasTextTools, paintLines } from './raster-text';
import { layoutTable } from './slide-table-layout';
import { DEFAULT_FONT_STACK, layoutParagraphs } from './slide-text-layout';

export interface RasterEnv {
  tools: CanvasTextTools;
  base: BaseFont;
  theme: SlideTheme;
  /** Decoded SVG images of shapes and chart bodies, by element id (null = failed, painter draws a placeholder). */
  svgImages: Map<string, HTMLImageElement | null>;
  bitmaps: Map<string, HTMLImageElement | null>;
  chartParts: Map<string, ChartSvgParts>;
}

type Ctx = CanvasRenderingContext2D;

export function paintPlaceholder(ctx: Ctx, el: { x: number; y: number; w: number; h: number }): void {
  ctx.save();
  ctx.strokeStyle = '#94A3B8';
  ctx.lineWidth = 1;
  ctx.setLineDash([4, 3]);
  ctx.strokeRect(el.x + 0.5, el.y + 0.5, Math.max(0, el.w - 1), Math.max(0, el.h - 1));
  ctx.beginPath();
  ctx.moveTo(el.x, el.y);
  ctx.lineTo(el.x + el.w, el.y + el.h);
  ctx.moveTo(el.x + el.w, el.y);
  ctx.lineTo(el.x, el.y + el.h);
  ctx.stroke();
  ctx.restore();
}

export function paintShape(ctx: Ctx, env: RasterEnv, el: ShapeElement): void {
  const img = env.svgImages.get(el.id);
  if (img) ctx.drawImage(img, el.x, el.y, el.w, el.h);
  else paintPlaceholder(ctx, el);
  if (!el.paragraphs.length) return;
  // DOM: .hop-sl-shape-txt is a centered flex column (padding 6px 8px, default color white).
  const layout = layoutParagraphs(
    el.paragraphs,
    { width: el.w, height: el.h, verticalAlign: 'middle', defaultColor: '#FFFFFF', baseFontSize: env.base.size, baseFontFamily: env.base.family, bulletColor: env.base.color },
    env.tools.measure,
    env.tools.metrics,
  );
  paintLines(ctx, layout.lines, el.x, el.y, { x: el.x, y: el.y, w: el.w, h: el.h });
}

export function paintTextBox(ctx: Ctx, env: RasterEnv, el: TextElement): void {
  if (el.fill && el.fill !== 'none') {
    ctx.fillStyle = el.fill;
    ctx.fillRect(el.x, el.y, el.w, el.h);
  }
  let inset = 0;
  if (el.stroke && el.stroke !== 'none' && (el.strokeWidth ?? 0) > 0) {
    inset = Math.min(el.strokeWidth ?? 0, el.w / 2, el.h / 2);
    ctx.fillStyle = el.stroke;
    ctx.fillRect(el.x, el.y, el.w, inset);
    ctx.fillRect(el.x, el.y + el.h - inset, el.w, inset);
    ctx.fillRect(el.x, el.y + inset, inset, el.h - inset * 2);
    ctx.fillRect(el.x + el.w - inset, el.y + inset, inset, el.h - inset * 2);
  }
  const layout = layoutParagraphs(
    el.paragraphs,
    { width: el.w, height: el.h, inset, verticalAlign: el.verticalAlign, defaultColor: env.theme.bodyColor, baseFontSize: env.base.size, baseFontFamily: env.base.family, bulletColor: env.base.color },
    env.tools.measure,
    env.tools.metrics,
  );
  paintLines(ctx, layout.lines, el.x, el.y, { x: el.x + inset, y: el.y + inset, w: el.w - inset * 2, h: el.h - inset * 2 });
}

export function paintTable(ctx: Ctx, env: RasterEnv, el: TableElement): void {
  const geo = layoutTable(el, { measure: env.tools.measure, metrics: env.tools.metrics, baseFontFamily: env.base.family, bodyColor: env.theme.bodyColor });
  const border = el.borderColor || '#CBD5E1';
  for (const cell of geo.cells) {
    const x = el.x + cell.x;
    const y = el.y + cell.y;
    if (cell.fill && cell.fill !== 'transparent') {
      ctx.fillStyle = cell.fill;
      ctx.fillRect(x, y, cell.w, cell.h);
    }
    paintLines(ctx, cell.layout.lines, x, y, { x, y, w: cell.w, h: cell.h });
  }
  ctx.strokeStyle = border;
  ctx.lineWidth = 1;
  for (const cell of geo.cells) ctx.strokeRect(el.x + cell.x + 0.5, el.y + cell.y + 0.5, Math.max(0, cell.w - 1), Math.max(0, cell.h - 1));
}

export function paintImage(ctx: Ctx, env: RasterEnv, el: ImageElement): void {
  const img = env.bitmaps.get(el.dataUrl);
  if (img) ctx.drawImage(img, el.x, el.y, el.w, el.h);
  else paintPlaceholder(ctx, el);
}

const ANCHOR: Record<'start' | 'middle' | 'end', CanvasTextAlign> = { start: 'left', middle: 'center', end: 'right' };

export function paintChartTexts(ctx: Ctx, parts: ChartSvgParts, box: { x: number; y: number; w: number; h: number }, family: string): void {
  // The SVG body sits letterboxed inside the element box (preserveAspectRatio meet), texts follow the same mapping.
  const k = Math.min(box.w / parts.viewWidth, box.h / parts.viewHeight);
  const ox = box.x + (box.w - parts.viewWidth * k) / 2;
  const oy = box.y + (box.h - parts.viewHeight * k) / 2;
  ctx.save();
  ctx.textBaseline = 'alphabetic';
  for (const t of parts.texts) {
    ctx.font = `${t.weight === 700 ? '700 ' : ''}${t.size * k}px ${family || DEFAULT_FONT_STACK}`;
    ctx.fillStyle = t.fill;
    ctx.textAlign = ANCHOR[t.anchor];
    ctx.fillText(t.text, ox + t.x * k, oy + t.y * k);
  }
  ctx.restore();
}

export function paintChart(ctx: Ctx, env: RasterEnv, el: ChartElement): void {
  const img = env.svgImages.get(el.id);
  const parts = env.chartParts.get(el.id);
  if (!img || !parts) {
    paintPlaceholder(ctx, el);
    return;
  }
  ctx.drawImage(img, el.x, el.y, el.w, el.h);
  paintChartTexts(ctx, parts, el, env.base.family);
}
