/** Browser-only canvas text helpers for the slide rasterizer: measuring, font preloading and painting layouts. */
import type { TextParagraph } from '../model/slide-model';
import {
  collectFontFamilies,
  DEFAULT_BASE_FONT_SIZE,
  DEFAULT_FONT_STACK,
  type FontMetrics,
  type MeasureFn,
  type MetricsFn,
  type PlacedLine,
} from './slide-text-layout';

export interface CanvasTextTools {
  measure: MeasureFn;
  metrics: MetricsFn;
}

export function createCanvasTextTools(): CanvasTextTools {
  const ctx = document.createElement('canvas').getContext('2d');
  const metricCache = new Map<string, FontMetrics>();
  return {
    measure: (text, font) => {
      if (!ctx) return Array.from(text).length * 8;
      ctx.font = font;
      return ctx.measureText(text).width;
    },
    metrics: (font, size) => {
      const cached = metricCache.get(font);
      if (cached) return cached;
      let result: FontMetrics = { ascent: size * 0.88, descent: size * 0.22 };
      if (ctx) {
        ctx.font = font;
        const m = ctx.measureText('Mg가');
        if (Number.isFinite(m.fontBoundingBoxAscent) && Number.isFinite(m.fontBoundingBoxDescent)) {
          // Blink rounds ascent and descent to whole pixels before computing the baseline inside a line box.
          result = { ascent: Math.round(m.fontBoundingBoxAscent), descent: Math.round(m.fontBoundingBoxDescent) };
        }
      }
      metricCache.set(font, result);
      return result;
    },
  };
}

export interface BaseFont {
  size: number;
  family: string;
  color: string;
}

/** The font the slide DOM inherits (stage/body computed style); a constant stack outside the app. */
export function resolveBaseFont(): BaseFont {
  const fallback: BaseFont = { size: DEFAULT_BASE_FONT_SIZE, family: DEFAULT_FONT_STACK, color: '#333333' };
  if (typeof document === 'undefined' || typeof getComputedStyle !== 'function') return fallback;
  const host = document.querySelector('.hop-sl-stage') ?? document.body;
  if (!host) return fallback;
  const cs = getComputedStyle(host);
  const size = Number.parseFloat(cs.fontSize);
  return {
    size: Number.isFinite(size) && size > 0 ? size : fallback.size,
    family: cs.fontFamily || fallback.family,
    color: cs.color || fallback.color,
  };
}

/** Canvas text only uses a web font that is already loaded: request every family/weight the slide needs first. */
export async function preloadFonts(families: Iterable<string>, text: string, timeoutMs = 4000): Promise<void> {
  const fonts = typeof document !== 'undefined' ? document.fonts : undefined;
  if (!fonts || typeof fonts.load !== 'function') return;
  const sample = Array.from(new Set(Array.from(text))).join('').slice(0, 1500) || 'Aa가';
  const jobs: Promise<unknown>[] = [];
  for (const family of new Set(families)) {
    const quoted = `"${family.replace(/["\\]/g, '')}"`;
    for (const weight of ['400', '700']) jobs.push(fonts.load(`${weight} 16px ${quoted}`, sample).catch(() => []));
  }
  let timer: ReturnType<typeof setTimeout> | undefined;
  const timeout = new Promise<void>((resolve) => {
    timer = setTimeout(resolve, timeoutMs);
  });
  try {
    await Promise.race([Promise.allSettled(jobs).then(() => fonts.ready), timeout]);
  } finally {
    if (timer !== undefined) clearTimeout(timer);
  }
}

export function familiesOfParagraphs(paragraphs: TextParagraph[], into: Set<string>): void {
  for (const family of collectFontFamilies(paragraphs)) into.add(family);
}

export interface ClipRect {
  x: number;
  y: number;
  w: number;
  h: number;
}

export function paintLines(ctx: CanvasRenderingContext2D, lines: PlacedLine[], originX: number, originY: number, clip?: ClipRect): void {
  if (!lines.length) return;
  ctx.save();
  if (clip) {
    ctx.beginPath();
    ctx.rect(clip.x, clip.y, clip.w, clip.h);
    ctx.clip();
  }
  ctx.textBaseline = 'alphabetic';
  ctx.textAlign = 'left';
  for (const line of lines) {
    for (const run of line.runs) {
      if (!run.text) continue;
      const x = originX + run.x;
      const y = originY + line.baseline;
      ctx.font = run.font;
      ctx.fillStyle = run.color;
      ctx.fillText(run.text, x, y);
      const thickness = Math.max(1, run.size / 16);
      if (run.underline) ctx.fillRect(x, y + run.size * 0.12, run.width, thickness);
      if (run.strikethrough) ctx.fillRect(x, y - run.size * 0.3, run.width, thickness);
    }
  }
  ctx.restore();
}
