/**
 * Compaction and hostile-input-safe revival of canvas elements (PURE).
 *
 * A canvas spec travels inside a document picture description (alt text), so a spec read back from a file is
 * UNTRUSTED: every field is validated and copied by name (never spread), numbers are clamped, colors pass the
 * conservative whitelist, picture data must be a small inline raster data URL, unknown kinds are dropped.
 * Compaction omits what revival restores by default (ids, names, animations, zero rotation, full opacity ...) and
 * the array order IS the stacking order, so zIndex is not stored either.
 */
import { normalizeChartSpec, parseChartSpecJson, slideChartToSpec, chartSpecToSlideFields } from '../../charts/chart-spec';
import { isSafeColor } from '../../charts/svg-util';
import {
  createId,
  type ChartElement,
  type ImageElement,
  type ShapeElement,
  type ShapePreset,
  type SlideElement,
  type TextAlign,
  type TextElement,
  type TextParagraph,
  type TextRun,
  type VerticalAlign,
} from '../model/slide-model';
import { MAX_CANVAS_ELEMENTS } from './canvas-deck';
import { DIAGRAM_SHAPES } from './canvas-elements';

type Json = Record<string, unknown>;

const LIMITS = {
  coord: 4000,
  size: 4000,
  fontMin: 4,
  fontMax: 400,
  strokeMax: 50,
  runs: 40,
  paragraphs: 60,
  runChars: 4000,
  nameChars: 80,
  altChars: 240,
  dataUrlChars: 28000,
} as const;

const SHAPE_SET: ReadonlySet<string> = new Set(DIAGRAM_SHAPES);
const IMAGE_URL = /^data:image\/(png|jpeg|gif|webp);base64,[A-Za-z0-9+/]+={0,2}$/;
const FONT_FAMILY = /^[\p{L}\p{N} ,._'-]{1,80}$/u;
// eslint-disable-next-line no-control-regex
const CONTROL_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g;

function isObject(value: unknown): value is Json {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function num(value: unknown, min: number, max: number, fallback: number): number {
  const n = typeof value === 'number' && Number.isFinite(value) ? value : fallback;
  return Math.min(max, Math.max(min, n));
}

function oneOf<T extends string>(value: unknown, allowed: readonly T[], fallback: T): T {
  return typeof value === 'string' && (allowed as readonly string[]).includes(value) ? (value as T) : fallback;
}

function color(value: unknown, fallback: string): string {
  return isSafeColor(value) ? value.trim() : fallback;
}

function cleanText(value: unknown, max: number): string {
  return typeof value === 'string' ? value.replace(CONTROL_CHARS, '').slice(0, max) : '';
}

// ---------------------------------------------------------------------------------------------------
// text
// ---------------------------------------------------------------------------------------------------

function reviveRun(raw: unknown): TextRun | null {
  if (!isObject(raw)) return null;
  const run: TextRun = { text: cleanText(raw.text, LIMITS.runChars) };
  if (raw.fontSize !== undefined) run.fontSize = num(raw.fontSize, LIMITS.fontMin, LIMITS.fontMax, 18);
  if (typeof raw.fontFamily === 'string' && FONT_FAMILY.test(raw.fontFamily)) run.fontFamily = raw.fontFamily;
  if (raw.bold === true) run.bold = true;
  if (raw.italic === true) run.italic = true;
  if (raw.underline === true) run.underline = true;
  if (raw.strikethrough === true) run.strikethrough = true;
  if (isSafeColor(raw.color)) run.color = raw.color.trim();
  return run;
}

function reviveParagraph(raw: unknown): TextParagraph | null {
  if (!isObject(raw)) return null;
  const runs = (Array.isArray(raw.runs) ? raw.runs : []).slice(0, LIMITS.runs).map(reviveRun).filter((r): r is TextRun => r !== null);
  const paragraph: TextParagraph = { runs: runs.length ? runs : [{ text: '' }] };
  paragraph.align = oneOf<TextAlign>(raw.align, ['left', 'center', 'right'], 'left');
  paragraph.bullet = oneOf(raw.bullet, ['none', 'bullet', 'number'] as const, 'none');
  paragraph.lineHeight = num(raw.lineHeight, 0.8, 3, 1.25);
  if (raw.level !== undefined) paragraph.level = Math.round(num(raw.level, 0, 8, 0));
  return paragraph;
}

function reviveParagraphs(raw: unknown): TextParagraph[] {
  return (Array.isArray(raw) ? raw : []).slice(0, LIMITS.paragraphs).map(reviveParagraph).filter((p): p is TextParagraph => p !== null);
}

function compactParagraph(p: TextParagraph): Json {
  const out: Json = {
    runs: p.runs.map((run) => {
      const r: Json = { text: run.text };
      if (run.fontSize !== undefined) r.fontSize = run.fontSize;
      if (run.fontFamily) r.fontFamily = run.fontFamily;
      if (run.bold) r.bold = true;
      if (run.italic) r.italic = true;
      if (run.underline) r.underline = true;
      if (run.strikethrough) r.strikethrough = true;
      if (run.color) r.color = run.color;
      return r;
    }),
  };
  if (p.align && p.align !== 'left') out.align = p.align;
  if (p.bullet && p.bullet !== 'none') out.bullet = p.bullet;
  if (p.lineHeight !== undefined && p.lineHeight !== 1.25) out.lineHeight = p.lineHeight;
  if (p.level) out.level = p.level;
  return out;
}

// ---------------------------------------------------------------------------------------------------
// elements
// ---------------------------------------------------------------------------------------------------

function baseFields(raw: Json, kind: SlideElement['kind'], index: number) {
  return {
    id: createId(kind),
    name: cleanText(raw.name, LIMITS.nameChars) || kind,
    x: Math.round(num(raw.x, -LIMITS.coord, LIMITS.coord, 0)),
    y: Math.round(num(raw.y, -LIMITS.coord, LIMITS.coord, 0)),
    w: Math.round(num(raw.w, 1, LIMITS.size, 100)),
    h: Math.round(num(raw.h, 1, LIMITS.size, 60)),
    rotation: Math.round(num(raw.rotation, -360, 360, 0)),
    opacity: num(raw.opacity, 0.05, 1, 1),
    zIndex: index + 1,
    animation: 'none' as const,
  };
}

function reviveText(raw: Json, index: number): TextElement {
  const el: TextElement = {
    ...baseFields(raw, 'text', index),
    kind: 'text',
    paragraphs: reviveParagraphs(raw.paragraphs),
    verticalAlign: oneOf<VerticalAlign>(raw.verticalAlign, ['top', 'middle', 'bottom'], 'top'),
  };
  if (isSafeColor(raw.fill) && raw.fill !== 'none') el.fill = raw.fill.trim();
  if (isSafeColor(raw.stroke) && raw.stroke !== 'none') {
    el.stroke = raw.stroke.trim();
    el.strokeWidth = num(raw.strokeWidth, 0, LIMITS.strokeMax, 1);
  }
  return el;
}

function reviveShape(raw: Json, index: number): ShapeElement | null {
  if (typeof raw.preset !== 'string' || !SHAPE_SET.has(raw.preset)) return null;
  const el: ShapeElement = {
    ...baseFields(raw, 'shape', index),
    kind: 'shape',
    preset: raw.preset as ShapePreset,
    fill: color(raw.fill, '#94A3B8'),
    stroke: color(raw.stroke, '#334155'),
    strokeWidth: num(raw.strokeWidth, 0, LIMITS.strokeMax, 1.5),
    paragraphs: reviveParagraphs(raw.paragraphs),
    verticalAlign: oneOf<VerticalAlign>(raw.verticalAlign, ['top', 'middle', 'bottom'], 'middle'),
  };
  if (raw.shadow === true) el.shadow = true;
  if (isObject(raw.fillGradient)) {
    const g = raw.fillGradient;
    el.fillGradient = { from: color(g.from, '#94A3B8'), to: color(g.to, '#94A3B8'), angleDeg: Math.round(num(g.angleDeg, 0, 360, 135)) };
  }
  return el;
}

function reviveImage(raw: Json, index: number): ImageElement | null {
  const url = raw.dataUrl;
  if (typeof url !== 'string' || url.length > LIMITS.dataUrlChars || !IMAGE_URL.test(url)) return null;
  const mime = `image/${IMAGE_URL.exec(url)?.[1] ?? 'png'}`;
  const el: ImageElement = { ...baseFields(raw, 'image', index), kind: 'image', dataUrl: url, mime };
  const alt = cleanText(raw.alt, LIMITS.altChars);
  if (alt) el.alt = alt;
  if (isSafeColor(raw.stroke) && raw.stroke !== 'none') {
    el.stroke = raw.stroke.trim();
    el.strokeWidth = num(raw.strokeWidth, 0, LIMITS.strokeMax, 1);
  }
  return el;
}

function reviveChart(raw: Json, index: number): ChartElement | null {
  const spec = parseChartSpecJson(JSON.stringify({
    kind: raw.chartType,
    title: raw.title,
    categories: raw.categories,
    series: raw.series,
    legend: raw.showLegend !== false,
  }));
  if (!spec) return null;
  const fields = chartSpecToSlideFields(spec);
  return {
    ...baseFields(raw, 'chart', index),
    kind: 'chart',
    chartType: fields.chartType,
    title: fields.title,
    categories: fields.categories,
    series: fields.series,
    showLegend: fields.showLegend,
  };
}

/** One element out of untrusted JSON, or null when it is not a supported, valid element. */
export function reviveElement(raw: unknown, index: number): SlideElement | null {
  if (!isObject(raw)) return null;
  switch (raw.kind) {
    case 'text': return reviveText(raw, index);
    case 'shape': return reviveShape(raw, index);
    case 'image': return reviveImage(raw, index);
    case 'chart': return reviveChart(raw, index);
    default: return null;
  }
}

/** Revives a list (at most `MAX_CANVAS_ELEMENTS`); z-order = array order. */
export function reviveElements(raw: unknown): SlideElement[] {
  const out: SlideElement[] = [];
  if (!Array.isArray(raw)) return out;
  for (const item of raw) {
    if (out.length >= MAX_CANVAS_ELEMENTS) break;
    const el = reviveElement(item, out.length);
    if (el) out.push(el);
  }
  return out;
}

function compactBase(el: SlideElement): Json {
  const out: Json = { kind: el.kind, x: el.x, y: el.y, w: el.w, h: el.h };
  if (el.rotation) out.rotation = el.rotation;
  if (el.opacity !== undefined && el.opacity !== 1) out.opacity = el.opacity;
  return out;
}

/** Plain JSON of one element without ids, names, animation or zIndex (see module doc). */
export function compactElement(el: SlideElement): Json {
  const out = compactBase(el);
  if (el.kind === 'text') {
    if (el.fill) out.fill = el.fill;
    if (el.stroke) out.stroke = el.stroke;
    if (el.strokeWidth !== undefined && el.stroke) out.strokeWidth = el.strokeWidth;
    if (el.verticalAlign !== 'top') out.verticalAlign = el.verticalAlign;
    out.paragraphs = el.paragraphs.map(compactParagraph);
  } else if (el.kind === 'shape') {
    out.preset = el.preset;
    out.fill = el.fill;
    out.stroke = el.stroke;
    out.strokeWidth = el.strokeWidth;
    if (el.fillGradient) out.fillGradient = el.fillGradient;
    if (el.shadow) out.shadow = true;
    if (el.verticalAlign !== 'middle') out.verticalAlign = el.verticalAlign;
    if (el.paragraphs.length) out.paragraphs = el.paragraphs.map(compactParagraph);
  } else if (el.kind === 'image') {
    out.dataUrl = el.dataUrl;
    if (el.alt) out.alt = el.alt;
    if (el.stroke) out.stroke = el.stroke;
    if (el.strokeWidth !== undefined && el.stroke) out.strokeWidth = el.strokeWidth;
  } else if (el.kind === 'chart') {
    const spec = normalizeChartSpec(slideChartToSpec(el));
    out.chartType = el.chartType;
    out.title = spec.title ?? '';
    out.categories = spec.categories;
    out.series = el.series.map((s) => ({ name: s.name, color: s.color, values: s.values }));
    out.showLegend = el.showLegend;
  }
  return out;
}

/** Elements in stacking order (bottom first), compacted. Tables are not part of the canvas and are skipped. */
export function compactElements(elements: readonly SlideElement[]): Json[] {
  return [...elements]
    .filter((el) => el.kind !== 'table')
    .sort((a, b) => a.zIndex - b.zIndex)
    .map(compactElement);
}
