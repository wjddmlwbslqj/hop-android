/**
 * Slide / chart -> PNG. Shapes and chart bodies are drawn from the SAME SVG markup the DOM canvas uses
 * (slide-svg-markup.ts), text and tables come from the shared pure layout (slide-text-layout.ts), so exports match
 * the screen. Browser only (Image + canvas); never uses foreignObject, so the canvas is never tainted.
 */
import { buildChartSvgParts } from '../../charts/chart-svg-markup';
import type { ChartSpec } from '../../charts/chart-spec';
import type { PresentationDeck, Slide, SlideElement } from '../model/slide-model';
import { getSlideTheme, type SlideThemeId } from '../model/themes';
import {
  paintChart,
  paintChartTexts,
  paintImage,
  paintShape,
  paintTable,
  paintTextBox,
  type RasterEnv,
} from './raster-elements';
import { createCanvasTextTools, familiesOfParagraphs, preloadFonts, resolveBaseFont } from './raster-text';
import { cssGradientLine, expandBounds, rotatedBounds, SHAPE_SHADOW, type RasterLimits } from './raster-math';
import { buildChartElementSvgParts, buildShapeSvgMarkup } from './slide-svg-markup';
import { bytesToDataUrl, canvasToPngBytes, computeRasterSize, createRasterCanvas, loadSvgImage, RasterError } from './svg-raster';

export interface SlidePngResult {
  bytes: Uint8Array;
  /** Built lazily (base64 of a multi-MB PNG is not free); ZIP/doc export only needs `bytes`. */
  readonly dataUrl: string;
  pixelWidth: number;
  pixelHeight: number;
}

export interface SlideRasterOptions {
  limits?: RasterLimits;
  /** Override the slide background (CSS color); null = transparent. */
  background?: string | null;
  timeoutMs?: number;
}

type Ctx = CanvasRenderingContext2D;
type SlideSize = Pick<PresentationDeck, 'slideWidthPt' | 'slideHeightPt' | 'themeId'>;

function makeResult(bytes: Uint8Array, pixelWidth: number, pixelHeight: number): SlidePngResult {
  let cached: string | undefined;
  return {
    bytes,
    pixelWidth,
    pixelHeight,
    get dataUrl() {
      cached ??= bytesToDataUrl(bytes);
      return cached;
    },
  };
}

async function loadBitmap(dataUrl: string, timeoutMs: number): Promise<HTMLImageElement | null> {
  try {
    const img = new Image();
    const loaded = new Promise<void>((resolve, reject) => {
      img.onload = () => resolve();
      img.onerror = () => reject(new RasterError('decode-failed', 'Image failed to decode'));
    });
    img.src = dataUrl;
    let timer: ReturnType<typeof setTimeout> | undefined;
    const timeout = new Promise<never>((_resolve, reject) => {
      timer = setTimeout(() => reject(new RasterError('decode-timeout', 'Image decode timed out')), timeoutMs);
    });
    try {
      await Promise.race([loaded, timeout]);
    } finally {
      if (timer !== undefined) clearTimeout(timer);
    }
    return img;
  } catch {
    return null;
  }
}

async function preloadElementAssets(env: RasterEnv, elements: SlideElement[], sx: number, sy: number, timeoutMs: number): Promise<void> {
  const jobs: Promise<void>[] = [];
  elements.forEach((el, idx) => {
    const size = { w: Math.ceil(el.w * sx), h: Math.ceil(el.h * sy) };
    if (el.kind === 'shape') {
      jobs.push(loadSvgImage(buildShapeSvgMarkup(el, `r${idx}`, size), timeoutMs).then((img) => void env.svgImages.set(el.id, img), () => void env.svgImages.set(el.id, null)));
    } else if (el.kind === 'chart') {
      const parts = buildChartElementSvgParts(el, size, true);
      env.chartParts.set(el.id, parts);
      jobs.push(loadSvgImage(parts.markup, timeoutMs).then((img) => void env.svgImages.set(el.id, img), () => void env.svgImages.set(el.id, null)));
    } else if (el.kind === 'image' && !env.bitmaps.has(el.dataUrl)) {
      env.bitmaps.set(el.dataUrl, null);
      jobs.push(loadBitmap(el.dataUrl, timeoutMs).then((img) => void env.bitmaps.set(el.dataUrl, img)));
    }
  });
  await Promise.all(jobs);
}

function collectText(elements: SlideElement[]): { families: Set<string>; text: string } {
  const families = new Set<string>(['맑은 고딕']);
  let text = '';
  for (const el of elements) {
    if (el.kind === 'text' || el.kind === 'shape') {
      familiesOfParagraphs(el.paragraphs, families);
      text += el.paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join('');
    } else if (el.kind === 'table') {
      text += el.rows.map((r) => r.cells.map((c) => c.text).join('')).join('');
    } else if (el.kind === 'chart') {
      text += `${el.title}${el.categories.join('')}${el.series.map((s) => s.name).join('')}0123456789`;
    }
  }
  return { families, text };
}

function paintBody(ctx: Ctx, env: RasterEnv, el: SlideElement): void {
  if (el.kind === 'shape') paintShape(ctx, env, el);
  else if (el.kind === 'text') paintTextBox(ctx, env, el);
  else if (el.kind === 'table') paintTable(ctx, env, el);
  else if (el.kind === 'image') paintImage(ctx, env, el);
  else paintChart(ctx, env, el);
}

function paintRotated(ctx: Ctx, env: RasterEnv, el: SlideElement): void {
  ctx.save();
  if (el.rotation) {
    const cx = el.x + el.w / 2;
    const cy = el.y + el.h / 2;
    ctx.translate(cx, cy);
    ctx.rotate((el.rotation * Math.PI) / 180);
    ctx.translate(-cx, -cy);
  }
  paintBody(ctx, env, el);
  ctx.restore();
}

/**
 * CSS applies opacity and drop-shadow to the element as a whole (shape + its text); per-draw-call alpha would
 * double-blend overlapping parts, so such elements are painted into a scratch layer first.
 */
function paintWithEffects(ctx: Ctx, env: RasterEnv, el: SlideElement, sx: number, sy: number, slideW: number, slideH: number): void {
  const opacity = Math.min(1, Math.max(0, el.opacity ?? 1));
  const shadow = el.kind === 'shape' && el.shadow === true;
  if (opacity >= 1 && !shadow) {
    paintRotated(ctx, env, el);
    return;
  }
  const margin = shadow ? SHAPE_SHADOW.blur * 2 + SHAPE_SHADOW.offsetY : 2;
  const b = expandBounds(rotatedBounds(el, el.rotation), margin);
  const x0 = Math.max(0, b.x);
  const y0 = Math.max(0, b.y);
  const px = Math.floor(x0 * sx);
  const py = Math.floor(y0 * sy);
  const pw = Math.ceil(Math.min(slideW, b.x + b.w) * sx) - px;
  const ph = Math.ceil(Math.min(slideH, b.y + b.h) * sy) - py;
  if (pw <= 0 || ph <= 0) return;
  const layer = createRasterCanvas(pw, ph);
  layer.ctx.setTransform(sx, 0, 0, sy, -px, -py);
  paintRotated(layer.ctx, env, el);
  ctx.save();
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.globalAlpha = opacity;
  if (shadow) {
    ctx.shadowColor = SHAPE_SHADOW.color;
    ctx.shadowBlur = SHAPE_SHADOW.blur * sx;
    ctx.shadowOffsetY = SHAPE_SHADOW.offsetY * sy;
  }
  ctx.drawImage(layer.canvas, px, py);
  ctx.restore();
}

function paintBackground(ctx: Ctx, w: number, h: number, slide: Pick<Slide, 'bg' | 'bgGradient'>, fallback: string, override?: string | null): void {
  if (override === null) return;
  if (override === undefined && slide.bgGradient) {
    const line = cssGradientLine(w, h, slide.bgGradient.angleDeg);
    const grad = ctx.createLinearGradient(line.x0, line.y0, line.x1, line.y1);
    grad.addColorStop(0, slide.bgGradient.from);
    grad.addColorStop(1, slide.bgGradient.to);
    ctx.fillStyle = grad;
  } else {
    ctx.fillStyle = override ?? slide.bg ?? fallback;
  }
  ctx.fillRect(0, 0, w, h);
}

async function renderElements(
  size: SlideSize,
  slide: Pick<Slide, 'bg' | 'bgGradient' | 'elements'>,
  scale: number,
  options: SlideRasterOptions,
): Promise<SlidePngResult> {
  const raster = computeRasterSize(size.slideWidthPt, size.slideHeightPt, scale, options.limits);
  const theme = getSlideTheme(size.themeId);
  const timeoutMs = options.timeoutMs ?? 8000;
  const elements = [...slide.elements].sort((a, b) => a.zIndex - b.zIndex);
  const base = resolveBaseFont();
  const env: RasterEnv = { tools: createCanvasTextTools(), base, theme, svgImages: new Map(), bitmaps: new Map(), chartParts: new Map() };

  const { families, text } = collectText(elements);
  families.add(theme.headingFont);
  families.add(theme.bodyFont);
  await Promise.all([preloadFonts(families, text), preloadElementAssets(env, elements, raster.scaleX, raster.scaleY, timeoutMs)]);

  const { canvas, ctx } = createRasterCanvas(raster.pxW, raster.pxH);
  ctx.setTransform(raster.scaleX, 0, 0, raster.scaleY, 0, 0);
  paintBackground(ctx, size.slideWidthPt, size.slideHeightPt, slide, theme.bg, options.background);
  for (const el of elements) {
    paintWithEffects(ctx, env, el, raster.scaleX, raster.scaleY, size.slideWidthPt, size.slideHeightPt);
  }
  return makeResult(await canvasToPngBytes(canvas), raster.pxW, raster.pxH);
}

/** Whole slide -> PNG (PNG export, "insert slide into document", handouts). Never rejects because of one bad element. */
export function renderSlidePng(deck: SlideSize, slide: Slide, scale = 2, options: SlideRasterOptions = {}): Promise<SlidePngResult> {
  return renderElements(deck, slide, scale, options);
}

export interface ElementsPngOptions extends SlideRasterOptions {
  width: number;
  height: number;
  scale?: number;
  themeId?: SlideThemeId;
}

/** An arbitrary mini-deck (side canvas): elements on a width x height artboard. White unless `background` is set (null = transparent). */
export function renderElementsPng(elements: SlideElement[], options: ElementsPngOptions): Promise<SlidePngResult> {
  const size: SlideSize = { slideWidthPt: options.width, slideHeightPt: options.height, themeId: options.themeId ?? 'clean' };
  const background = options.background === undefined ? '#FFFFFF' : options.background;
  return renderElements(size, { elements, bg: undefined, bgGradient: undefined }, options.scale ?? 3, { ...options, background });
}

export interface ChartPngOptions {
  width: number;
  height: number;
  scale?: number;
  frame?: boolean;
  limits?: RasterLimits;
  timeoutMs?: number;
}

/** A chart on its own (document insertion, side-sheet export). */
export async function renderChartSpecPng(spec: ChartSpec, options: ChartPngOptions): Promise<SlidePngResult> {
  const raster = computeRasterSize(options.width, options.height, options.scale ?? 3, options.limits);
  const parts = buildChartSvgParts(spec, {
    width: options.width,
    height: options.height,
    renderWidth: raster.pxW,
    renderHeight: raster.pxH,
    omitText: true,
    frame: options.frame,
  });
  const base = resolveBaseFont();
  const sample = parts.texts.map((t) => t.text).join('');
  const [img] = await Promise.all([loadSvgImage(parts.markup, options.timeoutMs), preloadFonts(['맑은 고딕'], sample)]);
  const { canvas, ctx } = createRasterCanvas(raster.pxW, raster.pxH);
  ctx.setTransform(raster.scaleX, 0, 0, raster.scaleY, 0, 0);
  ctx.drawImage(img, 0, 0, options.width, options.height);
  paintChartTexts(ctx, parts, { x: 0, y: 0, w: options.width, h: options.height }, base.family);
  return makeResult(await canvasToPngBytes(canvas), raster.pxW, raster.pxH);
}
