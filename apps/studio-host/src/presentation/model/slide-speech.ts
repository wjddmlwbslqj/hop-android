/**
 * Text-to-speech units for one slide (pure). Android TTS speaks one utterance at a time, so the
 * output is sentence sized: every unit is a short string (default <= 200 characters).
 *
 * Order: optional "slide N" label, title, body (text/shape paragraphs in reading order, bullet glyphs
 * removed), tables row by row ("cell, cell, cell"), chart (title, then one unit per series), image
 * alt text, notes last (preceded by the notes label). User-visible words come from `labels`.
 */
import { isCircularChartType, type ChartElement, type Slide, type TableElement } from './slide-model';
import {
  bodyTextElements, cleanText, collapseWhitespace, findTitleElement, firstLine, isPlaceholderSlideTitle, paragraphText,
  readingOrder, splitLongText, splitSentences, stripGlyphMarker,
} from './slide-text';

export interface SlideSpeechLabels {
  /** Spoken before the speaker notes, e.g. "발표자 노트". Required. */
  notes: string;
  /** Spoken before a table / chart / picture description. Omit to say nothing. */
  table?: string;
  chart?: string;
  image?: string;
  /** "Row 2" / "2행"; when present each table row is announced. */
  row?: (rowNumber: number) => string;
  /** "Slide 3 of 10"; used when `slideNumber` is given. */
  slide?: (index1: number, total: number) => string;
}

export interface SlideSpeechOptions {
  includeNotes: boolean;
  labels: SlideSpeechLabels;
  slideNumber?: { index1: number; total: number };
  /** Default 200. */
  maxUnitChars?: number;
  /** Default 400 (hard stop for pathological slides). */
  maxUnits?: number;
}

export type SpeechPart = 'label' | 'title' | 'body' | 'table' | 'chart' | 'image' | 'notes';

export interface SpeechSegment {
  text: string;
  part: SpeechPart;
  /** Source element, null for labels and notes. Use it to highlight what is being read. */
  elementId: string | null;
}

export const DEFAULT_MAX_UNIT_CHARS = 200;
export const DEFAULT_MAX_UNITS = 400;
const MAX_CHART_POINTS = 24;

function speakable(text: string): string {
  return collapseWhitespace(stripGlyphMarker(cleanText(text)));
}

export function formatSpeechNumber(value: number): string {
  if (!Number.isFinite(value)) return '';
  const rounded = Math.round(value * 100) / 100;
  return String(rounded);
}

function pushText(out: SpeechSegment[], text: string, part: SpeechPart, elementId: string | null, max: number): void {
  for (const sentence of splitSentences(text)) {
    for (const piece of splitLongText(sentence, max)) {
      const clean = speakable(piece);
      if (clean !== '' && /[\p{L}\p{N}]/u.test(clean)) out.push({ text: clean, part, elementId });
    }
  }
}

function tableSegments(el: TableElement, o: SlideSpeechOptions, max: number): SpeechSegment[] {
  const out: SpeechSegment[] = [];
  if (o.labels.table) out.push({ text: o.labels.table, part: 'table', elementId: el.id });
  el.rows.forEach((row, index) => {
    const cells = row.cells.map((c) => speakable(c.text)).filter((t) => t !== '');
    if (cells.length === 0) return;
    const prefix = o.labels.row ? `${o.labels.row(index + 1)}: ` : '';
    for (const piece of splitLongText(`${prefix}${cells.join(', ')}`, max)) out.push({ text: piece, part: 'table', elementId: el.id });
  });
  return out;
}

function seriesSummary(chart: ChartElement, seriesIndex: number): string {
  const s = chart.series[seriesIndex];
  const points: string[] = [];
  const n = Math.min(MAX_CHART_POINTS, Math.max(chart.categories.length, s.values.length));
  for (let i = 0; i < n; i += 1) {
    const value = i < s.values.length ? formatSpeechNumber(s.values[i]) : '';
    const label = speakable(chart.categories[i] ?? '');
    const point = [label, value].filter((x) => x !== '').join(' ');
    if (point) points.push(point);
  }
  const name = speakable(s.name);
  return `${name ? `${name}: ` : ''}${points.join(', ')}`;
}

function chartSegments(el: ChartElement, o: SlideSpeechOptions, max: number): SpeechSegment[] {
  const out: SpeechSegment[] = [];
  const head = [o.labels.chart, speakable(el.title)].filter((x) => x && x !== '').join(', ');
  if (head) out.push({ text: head, part: 'chart', elementId: el.id });
  const shown = isCircularChartType(el.chartType) ? el.series.slice(0, 1) : el.series;
  shown.forEach((_s, i) => {
    for (const piece of splitLongText(seriesSummary(el, i), max)) {
      if (/[\p{L}\p{N}]/u.test(piece)) out.push({ text: piece, part: 'chart', elementId: el.id });
    }
  });
  return out;
}

/** Segments with their source element ids (see module note for the order). */
export function buildSlideSpeechSegments(slide: Slide, options: SlideSpeechOptions): SpeechSegment[] {
  const max = options.maxUnitChars ?? DEFAULT_MAX_UNIT_CHARS;
  const out: SpeechSegment[] = [];
  if (options.slideNumber && options.labels.slide) {
    out.push({ text: options.labels.slide(options.slideNumber.index1, options.slideNumber.total), part: 'label', elementId: null });
  }
  const titleEl = findTitleElement(slide);
  const label = collapseWhitespace(slide.title ?? '');
  const headline = titleEl ? firstLine(titleEl.paragraphs.map(paragraphText).join('\n')) : (isPlaceholderSlideTitle(label) ? '' : label);
  if (headline) pushText(out, headline, 'title', titleEl?.id ?? null, max);
  if (titleEl) {
    // Lines of the title element after the headline (e.g. a subtitle in the same box).
    const rest = titleEl.paragraphs.map(paragraphText).join('\n').split(/\r?\n/).filter((l) => l.trim() !== '').slice(1);
    for (const line of rest) pushText(out, line, 'body', titleEl.id, max);
  }
  const bodyIds = new Set(bodyTextElements(slide).map((e) => e.id));
  for (const el of readingOrder(slide.elements)) {
    if (bodyIds.has(el.id) && (el.kind === 'text' || el.kind === 'shape')) {
      for (const p of el.paragraphs) pushText(out, paragraphText(p), 'body', el.id, max);
    } else if (el.kind === 'table') out.push(...tableSegments(el, options, max));
    else if (el.kind === 'chart') out.push(...chartSegments(el, options, max));
    else if (el.kind === 'image' && el.alt && options.labels.image) {
      out.push({ text: `${options.labels.image}: ${speakable(el.alt)}`, part: 'image', elementId: el.id });
    }
  }
  if (options.includeNotes && (slide.notes ?? '').trim() !== '') {
    out.push({ text: options.labels.notes, part: 'notes', elementId: null });
    pushText(out, slide.notes, 'notes', null, max);
  }
  return out.slice(0, options.maxUnits ?? DEFAULT_MAX_UNITS);
}

/** Sentence-sized strings for TTS (see `buildSlideSpeechSegments` for anchors). */
export function buildSlideSpeechUnits(slide: Slide, options: SlideSpeechOptions): string[] {
  return buildSlideSpeechSegments(slide, options).map((s) => s.text);
}
