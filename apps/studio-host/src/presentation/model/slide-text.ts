/**
 * Pure text helpers shared by the slide-side pure modules (find, stats, speech, Markdown, outline).
 * No DOM, no i18n: strings that reach the user are always passed in by the caller.
 *
 * Reading order = z-order (PowerPoint's reading order): ascending `zIndex`, ties broken by `y`,
 * `x` and finally the original index, so the result is stable.
 */
import type { PresentationDeck, ShapeElement, Slide, SlideElement, TextElement, TextParagraph } from './slide-model';

export type TextBearingElement = TextElement | ShapeElement;

const PLACEHOLDER_TITLE_RE = /^(?:새\s*슬라이드|슬라이드\s*\d+|new\s+slide|slide\s*\d+)$/i;
const TITLE_NAME_EN_RE = /^(?:(?:section|slide|main)\s+)?title\b/i;
const TITLE_NAME_KO_RE = /^(?:섹션\s*)?제목(?:\s*\d+)?$/;
/** Heading-sized text starts here when no element is named like a title. */
export const TITLE_MIN_FONT_PT = 24;
const INVISIBLE_RE = /[​-‍⁠﻿]/g;
// eslint-disable-next-line no-control-regex
const CONTROL_RE = /[\u0000-\u0008\u000b-\u001f\u007f-\u009f￼]/g;

export function isTextBearing(el: SlideElement): el is TextBearingElement {
  return el.kind === 'text' || (el.kind === 'shape' && el.paragraphs.length > 0);
}

export function paragraphText(p: TextParagraph): string {
  return p.runs.map((r) => r.text).join('');
}

/** Removes control characters and zero-width characters (keeps `\n` and `\t`). */
export function cleanText(text: string): string {
  return text.replace(CONTROL_RE, '').replace(INVISIBLE_RE, '');
}

export function collapseWhitespace(text: string): string {
  return cleanText(text).replace(/\s+/g, ' ').trim();
}

export function firstLine(text: string): string {
  for (const line of text.split(/\r?\n|\r/)) {
    const trimmed = collapseWhitespace(line);
    if (trimmed) return trimmed;
  }
  return '';
}

export function codePointLength(text: string): number {
  let n = 0;
  for (const _ of text) n += 1; // eslint-disable-line @typescript-eslint/no-unused-vars
  return n;
}

export function isPlaceholderSlideTitle(title: string): boolean {
  const t = title.trim();
  return t === '' || PLACEHOLDER_TITLE_RE.test(t);
}

/** Stable z-order (see module note). Returns a new array. */
export function readingOrder<T extends SlideElement>(elements: readonly T[]): T[] {
  return elements
    .map((el, index) => ({ el, index }))
    .sort((a, b) => a.el.zIndex - b.el.zIndex || a.el.y - b.el.y || a.el.x - b.el.x || a.index - b.index)
    .map((entry) => entry.el);
}

function elementPlainText(el: TextBearingElement): string {
  return el.paragraphs.map(paragraphText).join('\n');
}

function hasText(el: TextBearingElement): boolean {
  return elementPlainText(el).trim() !== '';
}

/** Font size (pt) of the first non-empty run, 0 when the element has no text. */
export function leadFontSize(el: TextBearingElement): number {
  for (const p of el.paragraphs) {
    for (const r of p.runs) if (r.text.trim() !== '') return r.fontSize ?? 16;
  }
  return 0;
}

function isNamedTitle(name: string): boolean {
  const n = name.trim();
  return TITLE_NAME_EN_RE.test(n) || TITLE_NAME_KO_RE.test(n);
}

/**
 * The element that carries the visible slide title: first (reading order) text element whose name
 * looks like a title ("Title 1", "제목", "섹션 제목", "Section Title"; never "Subtitle"/"부제목"),
 * else the text box with the largest lead font size when that size is >= TITLE_MIN_FONT_PT
 * (ties: smaller `y`), else null. Shapes are only considered by name. With `allowEmpty`, a title-named
 * element without text is also accepted (used to write a title into a fresh slide).
 */
export function findTitleElement(slide: Slide, options: { allowEmpty?: boolean } = {}): TextBearingElement | null {
  const ordered = readingOrder(slide.elements).filter(isTextBearing).filter(hasText);
  const isNamed = (el: TextBearingElement): boolean => isNamedTitle(el.name) && (el.kind === 'text' || el.preset !== 'line');
  const named = ordered.find(isNamed) ?? (options.allowEmpty ? readingOrder(slide.elements).filter(isTextBearing).find(isNamed) : undefined);
  if (named) return named;
  let best: TextBearingElement | null = null;
  for (const el of ordered) {
    if (el.kind !== 'text') continue;
    const size = leadFontSize(el);
    if (size < TITLE_MIN_FONT_PT) continue;
    if (!best || size > leadFontSize(best) || (size === leadFontSize(best) && el.y < best.y)) best = el;
  }
  return best;
}

export type TitleSource = 'element' | 'label' | 'text' | 'placeholder' | 'none';

export interface SlideTitleInfo {
  text: string;
  /** element: visible title element; label: Slide.title; text: first text line (no title element); placeholder: generated label; none. */
  source: TitleSource;
  /** Set for 'element' and 'text'. */
  elementId?: string;
}

/**
 * Headline of a slide and where it came from. The visible title element wins (named, then
 * heading-sized); otherwise the `Slide.title` label when it is not a generated placeholder;
 * otherwise the first text line of the slide; finally the raw label (a placeholder) or ''.
 */
export function describeSlideTitle(slide: Slide): SlideTitleInfo {
  const titleEl = findTitleElement(slide);
  if (titleEl) {
    const line = firstLine(elementPlainText(titleEl));
    if (line) return { text: line, source: 'element', elementId: titleEl.id };
  }
  const label = collapseWhitespace(slide.title ?? '');
  if (label && !isPlaceholderSlideTitle(label)) return { text: label, source: 'label' };
  for (const el of readingOrder(slide.elements).filter(isTextBearing)) {
    const line = firstLine(elementPlainText(el));
    if (line) return { text: line, source: 'text', elementId: el.id };
  }
  return label ? { text: label, source: 'placeholder' } : { text: '', source: 'none' };
}

export function deriveSlideTitle(slide: Slide): string {
  return describeSlideTitle(slide).text;
}

/** Text/shape elements except the title element, in reading order. */
export function bodyTextElements(slide: Slide): TextBearingElement[] {
  const title = findTitleElement(slide);
  return readingOrder(slide.elements).filter(isTextBearing).filter((el) => el !== title);
}

export function deckTitleWithoutExtension(deck: Pick<PresentationDeck, 'title'>): string {
  return deck.title.replace(/\.(pptx|ppt)$/i, '').trim();
}

// ---------------------------------------------------------------------------------------------
// Sentences and bullets
// ---------------------------------------------------------------------------------------------

const WIDE_TERMINATORS = new Set(['。', '！', '？']);
const TERMINATORS = new Set(['.', '?', '!', '。', '！', '？']);
const CLOSERS = new Set(['"', "'", '”', '’', ')', '）', ']', '」', '』', '〉', '》', '】']);
const ABBREVIATION_RE = /(?:^|[\s(])(?:mr|mrs|ms|dr|prof|sr|jr|vs|etc|e\.g|i\.e|inc|ltd|co|no|fig|st|approx|cf)$/i;

function isSentenceBoundary(text: string, start: number, at: number, next: number): boolean {
  const ch = text[at];
  if (WIDE_TERMINATORS.has(ch)) return true;
  if (next < text.length && !/\s/.test(text[next])) return false;
  if (ch !== '.') return true;
  const before = text.slice(start, at);
  if (/^\d{1,3}$/.test(before.trim())) return false; // "1. Intro" list marker
  return !ABBREVIATION_RE.test(before);
}

/**
 * Splits text into sentences. Handles Korean/CJK terminators (。！？ need no following space),
 * ASCII `. ? !` only before whitespace/end (so "3.5%", "v1.2", "www.a.com" stay whole), common
 * Latin abbreviations, "1. " list markers, closing quotes/brackets, and hard line breaks.
 */
export function splitSentences(text: string): string[] {
  const out: string[] = [];
  const push = (from: number, to: number): void => {
    const piece = text.slice(from, to).trim();
    if (piece) out.push(piece);
  };
  let start = 0;
  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i];
    if (ch === '\n' || ch === '\r') {
      push(start, i);
      start = i + 1;
      continue;
    }
    if (!TERMINATORS.has(ch)) continue;
    let j = i + 1;
    while (j < text.length && (TERMINATORS.has(text[j]) || CLOSERS.has(text[j]))) j += 1;
    if (isSentenceBoundary(text, start, i, j)) {
      push(start, j);
      start = j;
    }
    i = j - 1;
  }
  push(start, text.length);
  return out;
}

const WIDE_SOFT = new Set(['，', '、', '；', '：']);
const ASCII_SOFT = new Set([',', ';', ':']);

function safeCut(text: string, index: number): number {
  const code = text.charCodeAt(index - 1);
  return code >= 0xd800 && code <= 0xdbff ? index - 1 : index;
}

function findSoftCut(rest: string, max: number): number {
  const floor = max * 0.4;
  for (let i = Math.min(max, rest.length - 1); i > floor; i -= 1) {
    const ch = rest[i - 1];
    if (WIDE_SOFT.has(ch) || (ASCII_SOFT.has(ch) && /\s/.test(rest[i] ?? ' '))) return i;
  }
  const space = rest.lastIndexOf(' ', max);
  return space > floor ? space : safeCut(rest, max);
}

/** Splits an over-long text at clause punctuation, else spaces, else a surrogate-safe hard cut. */
export function splitLongText(text: string, maxChars: number): string[] {
  const max = Math.max(8, Math.trunc(maxChars));
  const out: string[] = [];
  let rest = text.trim();
  while (rest.length > max) {
    const cut = findSoftCut(rest, max);
    out.push(rest.slice(0, cut).trim());
    rest = rest.slice(cut).trim();
  }
  if (rest) out.push(rest);
  return out.filter((piece) => piece !== '');
}

const GLYPH_MARKER_RE = /^\s*[•◦▪▫●○■□◆◇▶▷►‣⁃·※✓✔➢➤➔→]+\s*/;
const DASH_MARKER_RE = /^\s*[-–—*+]\s+/;
const NUMBER_MARKER_RE = /^\s*(?:\(?\d{1,3}[.)]|[가-하][.)]|[A-Za-z][.)])\s+/;

/** Removes a leading bullet glyph ("• ", "- ", "▶") but keeps numbering ("1. "). */
export function stripGlyphMarker(line: string): string {
  return line.replace(GLYPH_MARKER_RE, '').replace(DASH_MARKER_RE, '');
}

/** Removes bullet glyphs and "1. / 1) / (1) / 가. / a." numbering. */
export function stripListMarker(line: string): string {
  return stripGlyphMarker(line).replace(NUMBER_MARKER_RE, '');
}
