/**
 * PURE text layout that mirrors how the slide DOM lays out `renderParagraphElements` (flex column, padding 6px 8px,
 * paragraph margin-bottom 3px, `line-height` as a font-size multiple, inline bullet span, normal word wrapping where
 * Korean/CJK may break between any two characters). Width measurement is injected so this runs in Node tests; the
 * PNG rasterizer injects canvas `measureText`.
 */
import type { TextParagraph, TextRun, VerticalAlign } from '../model/slide-model';
import { isSpaceChar } from './slide-text-chars';
import { segments, toAtoms, WidthCache, wrapAtoms, type Glyph, type MeasureFn, type StyleRun } from './slide-text-wrap';

export type { MeasureFn } from './slide-text-wrap';
export interface FontMetrics {
  ascent: number;
  descent: number;
}
export type MetricsFn = (font: string, size: number) => FontMetrics;

export interface TextLayoutOptions {
  width: number;
  height: number;
  /** Border width the DOM text body sits inside (text boxes with a stroke). */
  inset?: number;
  verticalAlign: VerticalAlign;
  defaultColor: string;
  /** Inherited (container) font size, used for runs without fontSize, bullets and the line strut. */
  baseFontSize?: number;
  baseFontFamily?: string;
  paddingX?: number;
  paddingY?: number;
  paragraphGap?: number;
  defaultLineHeight?: number;
  /** Fixed bullet color (DOM: inherited container color); default = first run color. */
  bulletColor?: string;
}

export interface PlacedRun {
  text: string;
  font: string;
  size: number;
  color: string;
  underline: boolean;
  strikethrough: boolean;
  x: number;
  width: number;
}

export interface PlacedLine {
  runs: PlacedRun[];
  top: number;
  height: number;
  baseline: number;
  paragraph: number;
}

export interface TextLayoutResult {
  lines: PlacedLine[];
  contentHeight: number;
  offsetY: number;
}

export const DEFAULT_BASE_FONT_SIZE = 16;
/**
 * In the DOM `font-family: <run family>` REPLACES the inherited stack, so a family that is not installed falls back to the
 * browser's standard font (serif). Canvas resolves unknown families differently, so the fallback is spelled out. If
 * renderParagraphElements ever appends a real fallback stack, change this constant to the same stack.
 */
export const RUN_FONT_FALLBACK = 'serif';
export const DEFAULT_FONT_STACK = '"맑은 고딕", "Malgun Gothic", "Apple SD Gothic Neo", "Noto Sans KR", "Noto Sans CJK KR", sans-serif';

export function quoteFamily(name: string): string {
  return `"${name.replace(/["\\]/g, '')}"`;
}

export function fontString(run: TextRun, baseSize: number, baseFamily: string): string {
  const size = run.fontSize && run.fontSize > 0 ? run.fontSize : baseSize;
  const family = run.fontFamily ? `${quoteFamily(run.fontFamily)}, ${RUN_FONT_FALLBACK}` : baseFamily;
  return `${run.italic ? 'italic ' : ''}${run.bold ? '700 ' : ''}${size}px ${family}`;
}

function styleOf(run: TextRun, color: string, baseSize: number, baseFamily: string): StyleRun {
  const size = run.fontSize && run.fontSize > 0 ? run.fontSize : baseSize;
  return {
    font: fontString(run, baseSize, baseFamily),
    size,
    color: run.color ?? color,
    underline: Boolean(run.underline),
    strikethrough: Boolean(run.strikethrough),
  };
}

function defaultMetrics(_font: string, size: number): FontMetrics {
  return { ascent: size * 0.88, descent: size * 0.22 };
}

/** Collapse runs of CSS whitespace (white-space: normal); NBSP (\u00a0) is preserved. */
function buildGlyphs(paragraph: TextParagraph, index: number, o: Required<Pick<TextLayoutOptions, 'defaultColor' | 'baseFontSize' | 'baseFontFamily'>> & { bulletColor?: string }): Glyph[] {
  const out: Glyph[] = [];
  const push = (ch: string, style: StyleRun) => {
    if (isSpaceChar(ch)) {
      const prev = out[out.length - 1];
      if (!prev || prev.ch === ' ') return; // leading / consecutive spaces collapse
      out.push({ ch: ' ', style });
    } else {
      out.push({ ch, style });
    }
  };
  const first = paragraph.runs[0] ?? { text: '' };
  if (paragraph.bullet === 'bullet' || paragraph.bullet === 'number') {
    const bulletStyle = styleOf({ text: '' }, o.bulletColor ?? first.color ?? o.defaultColor, o.baseFontSize, o.baseFontFamily);
    for (const ch of paragraph.bullet === 'bullet' ? '• ' : `${index + 1}. `) push(ch, bulletStyle);
  }
  for (const run of paragraph.runs) {
    const style = styleOf(run, o.defaultColor, o.baseFontSize, o.baseFontFamily);
    for (const ch of Array.from(run.text || '\u00a0')) push(ch, style);
  }
  while (out.length && out[out.length - 1].ch === ' ') out.pop();
  return out;
}

interface LineBuild {
  glyphs: Glyph[];
  paragraph: number;
  lh: number;
  align: 'left' | 'center' | 'right';
}

function finalizeRuns(glyphs: Glyph[], cache: WidthCache, startX: number): { runs: PlacedRun[]; width: number } {
  const runs: PlacedRun[] = [];
  let x = startX;
  for (const seg of segments(glyphs)) {
    const width = cache.width(seg.text, seg.style.font);
    runs.push({ text: seg.text, font: seg.style.font, size: seg.style.size, color: seg.style.color, underline: seg.style.underline, strikethrough: seg.style.strikethrough, x, width });
    x += width;
  }
  return { runs, width: x - startX };
}

interface PlaceContext {
  cache: WidthCache;
  metrics: MetricsFn;
  baseSize: number;
  baseFamily: string;
  avail: number;
  originX: number;
}

/** One wrapped line -> runs positioned for its alignment, plus its height and baseline relative to the line top. */
function placeLine(b: LineBuild, ctx: PlaceContext): Omit<PlacedLine, 'top'> {
  const maxSize = b.glyphs.reduce((m, g) => Math.max(m, g.style.size), 0);
  const height = Math.max(maxSize, ctx.baseSize) * b.lh;
  const dominant = b.glyphs.find((g) => g.style.size === maxSize)?.style;
  const m = ctx.metrics(dominant?.font ?? `${ctx.baseSize}px ${ctx.baseFamily}`, dominant?.size ?? ctx.baseSize);
  const lineWidth = finalizeRuns(b.glyphs, ctx.cache, 0).width;
  const free = Math.max(0, ctx.avail - lineWidth);
  const xOffset = b.align === 'center' ? free / 2 : b.align === 'right' ? free : 0;
  const { runs } = finalizeRuns(b.glyphs, ctx.cache, ctx.originX + xOffset);
  return { runs, height, baseline: (height - (m.ascent + m.descent)) / 2 + m.ascent, paragraph: b.paragraph };
}

export function layoutParagraphs(
  paragraphs: TextParagraph[],
  options: TextLayoutOptions,
  measure: MeasureFn,
  metrics: MetricsFn = defaultMetrics,
): TextLayoutResult {
  const baseSize = options.baseFontSize ?? DEFAULT_BASE_FONT_SIZE;
  const baseFamily = options.baseFontFamily ?? DEFAULT_FONT_STACK;
  const inset = options.inset ?? 0;
  const padX = options.paddingX ?? 8;
  const padY = options.paddingY ?? 6;
  const gap = options.paragraphGap ?? 3;
  const avail = Math.max(1, options.width - inset * 2 - padX * 2);
  const availH = options.height - inset * 2 - padY * 2;
  const cache = new WidthCache(measure);
  const resolved = { defaultColor: options.defaultColor, baseFontSize: baseSize, baseFontFamily: baseFamily, bulletColor: options.bulletColor };

  const built: LineBuild[] = [];
  paragraphs.forEach((p, index) => {
    const lh = p.lineHeight && p.lineHeight > 0 ? p.lineHeight : (options.defaultLineHeight ?? 1.25);
    const glyphs = buildGlyphs(p, index, resolved);
    const lines = glyphs.length ? wrapAtoms(toAtoms(glyphs), avail, cache) : [[]];
    for (const line of lines) built.push({ glyphs: line, paragraph: index, lh, align: p.align ?? 'left' });
  });

  const placed: PlacedLine[] = [];
  let y = 0;
  let contentHeight = 0;
  built.forEach((b, i) => {
    const line = placeLine(b, { cache, metrics, baseSize, baseFamily, avail, originX: inset + padX });
    placed.push({ ...line, top: y, baseline: y + line.baseline });
    y += line.height;
    contentHeight += line.height;
    const lastOfParagraph = i === built.length - 1 || built[i + 1].paragraph !== b.paragraph;
    if (lastOfParagraph) {
      y += gap;
      contentHeight += gap;
    }
  });

  const offsetY = options.verticalAlign === 'middle' ? (availH - contentHeight) / 2 : options.verticalAlign === 'bottom' ? availH - contentHeight : 0;
  const originY = inset + padY + offsetY;
  for (const line of placed) {
    line.top += originY;
    line.baseline += originY;
  }
  return { lines: placed, contentHeight, offsetY };
}

/** Distinct font family names used by the paragraphs (for font preloading). */
export function collectFontFamilies(paragraphs: TextParagraph[]): Set<string> {
  const out = new Set<string>();
  for (const p of paragraphs) for (const run of p.runs) if (run.fontFamily) out.add(run.fontFamily);
  return out;
}
