/**
 * Deck statistics and a documented talk-time estimate (pure).
 *
 * Counting semantics (same as the document word count): a "word" is a whitespace-delimited token
 * (for Korean that is an eojeol), "chars" are Unicode code points including spaces, "charsNoSpaces"
 * excludes every whitespace character.
 *
 * Groups: title = the visible title element's text (see `findTitleElement`); body = every other
 * text/shape paragraph, table cell and chart text; notes = the speaker notes.
 *
 * Speaking-rate model (all numbers are options):
 *  - Hangul / Han / Kana characters are timed per character: `charsPerMinute` (default 300, a calm
 *    presentation pace of about 5 syllables per second).
 *  - Every other whitespace-delimited token (Latin words, numbers, symbols) counts as a word at
 *    `wordsPerMinute` (default 130).
 *  - A slide with speaker notes is timed from its notes (the script is what is said aloud); a slide
 *    without notes is timed from its title + body text (the presenter walks through the points).
 *  - Each table, chart and image adds `secondsPerVisual` (default 4) for pointing at it.
 *  - A slide with any content takes at least `minSecondsPerSlide` (default 5); a completely empty
 *    slide (no text, no notes, no objects) contributes 0.
 *  Seconds are rounded up per slide; the deck total is the sum of the per-slide values.
 */
import type { PresentationDeck, Slide, SlideElement } from './slide-model';
import {
  bodyTextElements, cleanText, findTitleElement, deriveSlideTitle, paragraphText,
} from './slide-text';

export interface TalkTimeOptions {
  charsPerMinute?: number;
  wordsPerMinute?: number;
  minSecondsPerSlide?: number;
  secondsPerVisual?: number;
}

export interface TextCounts { chars: number; charsNoSpaces: number; words: number }

export interface ObjectCounts { total: number; text: number; shape: number; image: number; table: number; chart: number }

export interface SlideStats {
  slideId: string;
  title: string;
  objects: ObjectCounts;
  titleCounts: TextCounts;
  bodyCounts: TextCounts;
  notesCounts: TextCounts;
  tableCells: number;
  estimatedTalkSeconds: number;
}

export interface DeckStats {
  slides: number;
  objects: ObjectCounts;
  /** Characters (with spaces) of all slide titles / bodies / notes. */
  titleChars: number;
  bodyChars: number;
  notesChars: number;
  titleCounts: TextCounts;
  bodyCounts: TextCounts;
  notesCounts: TextCounts;
  tableCells: number;
  slidesWithNotes: number;
  slidesWithoutTitle: number;
  estimatedTalkSeconds: number;
  /** `formatMmSs(estimatedTalkSeconds)` */
  estimatedTalkLabel: string;
  perSlide: SlideStats[];
}

export const DEFAULT_CHARS_PER_MINUTE = 300;
export const DEFAULT_WORDS_PER_MINUTE = 130;
export const DEFAULT_MIN_SECONDS_PER_SLIDE = 5;
export const DEFAULT_SECONDS_PER_VISUAL = 4;

const CJK_CHAR_RE = /[ᄀ-ᇿ㄰-㆏가-힯぀-ヿ㐀-䶿一-鿿豈-﫿ｦ-ﾟ]/gu;

export function emptyCounts(): TextCounts { return { chars: 0, charsNoSpaces: 0, words: 0 }; }

export function countText(text: string): TextCounts {
  const clean = cleanText(text);
  let chars = 0;
  let charsNoSpaces = 0;
  for (const ch of clean) {
    chars += 1;
    if (!/\s/.test(ch)) charsNoSpaces += 1;
  }
  const words = clean.split(/\s+/).filter((token) => token !== '').length;
  return { chars, charsNoSpaces, words };
}

function addCounts(a: TextCounts, b: TextCounts): TextCounts {
  return { chars: a.chars + b.chars, charsNoSpaces: a.charsNoSpaces + b.charsNoSpaces, words: a.words + b.words };
}

/** Speaking time of a text in seconds (fractional); see the module note for the model. */
export function estimateTalkSecondsRaw(text: string, opts: TalkTimeOptions = {}): number {
  const cpm = Math.max(1, opts.charsPerMinute ?? DEFAULT_CHARS_PER_MINUTE);
  const wpm = Math.max(1, opts.wordsPerMinute ?? DEFAULT_WORDS_PER_MINUTE);
  const clean = cleanText(text);
  const cjk = (clean.match(CJK_CHAR_RE) ?? []).length;
  const rest = clean.replace(CJK_CHAR_RE, ' ');
  const words = rest.split(/\s+/).filter((token) => /[\p{L}\p{N}]/u.test(token)).length;
  return (cjk / cpm) * 60 + (words / wpm) * 60;
}

export function estimateTalkSeconds(text: string, opts: TalkTimeOptions = {}): number {
  return Math.ceil(estimateTalkSecondsRaw(text, opts));
}

/** "mm:ss" with at least two minute digits (same output as the presenter timer): 125 -> "02:05". */
export function formatMmSs(totalSeconds: number): string {
  const s = Math.max(0, Math.round(Number.isFinite(totalSeconds) ? totalSeconds : 0));
  const mm = Math.floor(s / 60);
  const ss = s % 60;
  return `${String(mm).padStart(2, '0')}:${String(ss).padStart(2, '0')}`;
}

function countObjects(elements: readonly SlideElement[]): ObjectCounts {
  const c: ObjectCounts = { total: elements.length, text: 0, shape: 0, image: 0, table: 0, chart: 0 };
  for (const el of elements) c[el.kind] += 1;
  return c;
}

function bodyText(slide: Slide): { text: string; counts: TextCounts; tableCells: number } {
  const parts: string[] = [];
  let tableCells = 0;
  for (const el of bodyTextElements(slide)) parts.push(...el.paragraphs.map(paragraphText));
  for (const el of slide.elements) {
    if (el.kind === 'table') {
      for (const row of el.rows) { tableCells += row.cells.length; parts.push(...row.cells.map((c) => c.text)); }
    } else if (el.kind === 'chart') {
      parts.push(el.title, ...el.categories, ...el.series.map((s) => s.name));
    }
  }
  const text = parts.filter((p) => p.trim() !== '').join('\n');
  return { text, counts: countText(text), tableCells };
}

function talkSeconds(slide: Slide, opts: TalkTimeOptions, texts: { title: string; body: string }, objects: ObjectCounts): number {
  const notes = (slide.notes ?? '').trim();
  const spoken = notes !== '' ? notes : [texts.title, ...bodyTextOnlyParagraphs(slide)].join('\n');
  const visuals = objects.table + objects.chart + objects.image;
  const hasContent = spoken.trim() !== '' || texts.body.trim() !== '' || objects.total > 0;
  if (!hasContent) return 0;
  const raw = estimateTalkSeconds(spoken, opts) + visuals * (opts.secondsPerVisual ?? DEFAULT_SECONDS_PER_VISUAL);
  return Math.max(opts.minSecondsPerSlide ?? DEFAULT_MIN_SECONDS_PER_SLIDE, raw);
}

/** Paragraph text only (tables and charts are pointed at, not read out). */
function bodyTextOnlyParagraphs(slide: Slide): string[] {
  return bodyTextElements(slide).flatMap((el) => el.paragraphs.map(paragraphText));
}

export function computeSlideStats(slide: Slide, opts: TalkTimeOptions = {}): SlideStats {
  const titleEl = findTitleElement(slide);
  const titleText = titleEl ? titleEl.paragraphs.map(paragraphText).join('\n') : '';
  const body = bodyText(slide);
  const objects = countObjects(slide.elements);
  return {
    slideId: slide.id,
    title: deriveSlideTitle(slide),
    objects,
    titleCounts: countText(titleText),
    bodyCounts: body.counts,
    notesCounts: countText(slide.notes ?? ''),
    tableCells: body.tableCells,
    estimatedTalkSeconds: talkSeconds(slide, opts, { title: titleText, body: body.text }, objects),
  };
}

export function computeDeckStats(deck: PresentationDeck, opts: TalkTimeOptions = {}): DeckStats {
  const perSlide = deck.slides.map((s) => computeSlideStats(s, opts));
  const objects: ObjectCounts = { total: 0, text: 0, shape: 0, image: 0, table: 0, chart: 0 };
  let titleCounts = emptyCounts();
  let bodyCounts = emptyCounts();
  let notesCounts = emptyCounts();
  let tableCells = 0;
  let seconds = 0;
  for (const s of perSlide) {
    for (const key of Object.keys(objects) as Array<keyof ObjectCounts>) objects[key] += s.objects[key];
    titleCounts = addCounts(titleCounts, s.titleCounts);
    bodyCounts = addCounts(bodyCounts, s.bodyCounts);
    notesCounts = addCounts(notesCounts, s.notesCounts);
    tableCells += s.tableCells;
    seconds += s.estimatedTalkSeconds;
  }
  return {
    slides: deck.slides.length,
    objects,
    titleChars: titleCounts.chars,
    bodyChars: bodyCounts.chars,
    notesChars: notesCounts.chars,
    titleCounts,
    bodyCounts,
    notesCounts,
    tableCells,
    slidesWithNotes: deck.slides.filter((s) => (s.notes ?? '').trim() !== '').length,
    slidesWithoutTitle: perSlide.filter((s) => s.title.trim() === '').length,
    estimatedTalkSeconds: seconds,
    estimatedTalkLabel: formatMmSs(seconds),
    perSlide,
  };
}
