/**
 * Deck-wide literal search (pure). Public facade: `slide-find.ts`.
 *
 * Searched fields, in this stable order per slide: the `Slide.title` label (only when it is not
 * mirrored by a visible title element), then every element in reading order (text/shape paragraphs,
 * table cells row by row, chart title / categories / series names), then the speaker notes.
 * Matches never span two fields (paragraphs, cells, ...).
 */
import type { PresentationDeck, Slide, SlideElement } from './slide-model';
import { collapseWhitespace, findTitleElement, paragraphText, readingOrder } from './slide-text';

export type FindTarget =
  | { kind: 'slideTitle' }
  | { kind: 'notes' }
  | { kind: 'paragraph'; elementId: string; paragraph: number }
  | { kind: 'cell'; elementId: string; row: number; col: number }
  | { kind: 'chartTitle'; elementId: string }
  | { kind: 'chartCategory'; elementId: string; index: number }
  | { kind: 'chartSeries'; elementId: string; index: number };

export interface SlideFindMatch {
  slideId: string;
  slideIndex: number;
  /** Real element id, or the literals 'title' (the Slide.title label) and 'notes'. */
  elementId: string;
  target: FindTarget;
  /** Set for table cells. */
  cellRef?: { row: number; col: number };
  /** Ordinal of the field inside its slide (document order key together with `start`). */
  fieldIndex: number;
  /** UTF-16 offsets of the match inside the field text. */
  start: number;
  end: number;
  /** The matched text (original case). */
  text: string;
  /** Short single-line preview around the match. */
  context: string;
}

export type FindScope = 'all' | 'slide' | 'selection';

export interface FindOptions {
  matchCase?: boolean;
  /** Unicode-aware: a match may not touch a letter, digit, combining mark or underscore. */
  wholeWord?: boolean;
  /** Default 'all'. */
  scope?: FindScope;
  /** Slide for scope 'slide' / 'selection'; default `deck.activeSlideIndex`. */
  slideIndex?: number;
  /** Element ids for scope 'selection'. */
  selectedElementIds?: readonly string[];
  includeNotes?: boolean;
  includeSlideTitles?: boolean;
  /** Default 5000. */
  maxMatches?: number;
}

export interface FindResult {
  matches: SlideFindMatch[];
  truncated: boolean;
}

export interface SearchField {
  target: FindTarget;
  elementId: string;
  cellRef?: { row: number; col: number };
  text: string;
}

export const DEFAULT_MAX_MATCHES = 5000;
export const HARD_MAX_MATCHES = 100_000;
const WORD_CHAR = '[\\p{L}\\p{N}\\p{M}_]';

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/** Literal, Unicode-aware matcher; composed and decomposed Hangul/Latin both match. Null for ''. */
export function createFindRegExp(query: string, opts: { matchCase?: boolean; wholeWord?: boolean } = {}): RegExp | null {
  if (query === '') return null;
  const variants = [...new Set([query.normalize('NFC'), query.normalize('NFD')])].map(escapeRegExp);
  const body = variants.length > 1 ? `(?:${variants.join('|')})` : variants[0];
  const source = opts.wholeWord ? `(?<!${WORD_CHAR})${body}(?!${WORD_CHAR})` : body;
  return new RegExp(source, opts.matchCase ? 'gu' : 'giu');
}

export function targetKey(target: FindTarget): string {
  switch (target.kind) {
    case 'slideTitle':
    case 'notes': return target.kind;
    case 'paragraph': return `p|${target.elementId}|${target.paragraph}`;
    case 'cell': return `c|${target.elementId}|${target.row}|${target.col}`;
    case 'chartTitle': return `ct|${target.elementId}`;
    case 'chartCategory': return `cc|${target.elementId}|${target.index}`;
    default: return `cs|${target.elementId}|${target.index}`;
  }
}

function elementFields(el: SlideElement): SearchField[] {
  const out: SearchField[] = [];
  if (el.kind === 'text' || el.kind === 'shape') {
    el.paragraphs.forEach((p, paragraph) => out.push({ target: { kind: 'paragraph', elementId: el.id, paragraph }, elementId: el.id, text: paragraphText(p) }));
  } else if (el.kind === 'table') {
    el.rows.forEach((row, r) => row.cells.forEach((cell, c) => out.push({
      target: { kind: 'cell', elementId: el.id, row: r, col: c }, elementId: el.id, cellRef: { row: r, col: c }, text: cell.text,
    })));
  } else if (el.kind === 'chart') {
    out.push({ target: { kind: 'chartTitle', elementId: el.id }, elementId: el.id, text: el.title });
    el.categories.forEach((text, index) => out.push({ target: { kind: 'chartCategory', elementId: el.id, index }, elementId: el.id, text }));
    el.series.forEach((s, index) => out.push({ target: { kind: 'chartSeries', elementId: el.id, index }, elementId: el.id, text: s.name }));
  }
  return out;
}

/** True when the Slide.title label just repeats the visible title element (then it is synced, not searched). */
export function isMirroredSlideTitle(slide: Slide): boolean {
  const titleEl = findTitleElement(slide);
  if (!titleEl) return false;
  const first = titleEl.paragraphs.map(paragraphText).join('\n').split(/\r?\n/).map(collapseWhitespace).find((l) => l !== '') ?? '';
  return first !== '' && first === collapseWhitespace(slide.title ?? '');
}

export function slideSearchFields(slide: Slide, opts: { includeNotes?: boolean; includeSlideTitles?: boolean; onlyElementIds?: ReadonlySet<string> } = {}): SearchField[] {
  const out: SearchField[] = [];
  const only = opts.onlyElementIds;
  if (!only && opts.includeSlideTitles !== false && (slide.title ?? '') !== '' && !isMirroredSlideTitle(slide)) {
    out.push({ target: { kind: 'slideTitle' }, elementId: 'title', text: slide.title });
  }
  for (const el of readingOrder(slide.elements)) {
    if (only && !only.has(el.id)) continue;
    out.push(...elementFields(el));
  }
  if (!only && opts.includeNotes !== false && (slide.notes ?? '') !== '') {
    out.push({ target: { kind: 'notes' }, elementId: 'notes', text: slide.notes });
  }
  return out;
}

export function makeContext(text: string, start: number, end: number, radius = 24): string {
  const from = Math.max(0, start - radius);
  const to = Math.min(text.length, end + radius);
  const body = collapseWhitespace(text.slice(from, to));
  return `${from > 0 ? '…' : ''}${body}${to < text.length ? '…' : ''}`;
}

function slidesInScope(deck: PresentationDeck, opts: FindOptions): number[] {
  const scope = opts.scope ?? 'all';
  if (scope === 'all') return deck.slides.map((_s, i) => i);
  const idx = opts.slideIndex ?? deck.activeSlideIndex;
  return idx >= 0 && idx < deck.slides.length ? [idx] : [];
}

/** All matches of `query`, in document order. Empty query / hostile input never throws. */
export function findInDeck(deck: PresentationDeck, query: string, opts: FindOptions = {}): FindResult {
  const re = createFindRegExp(query, opts);
  const cap = Math.max(1, Math.min(opts.maxMatches ?? DEFAULT_MAX_MATCHES, HARD_MAX_MATCHES));
  const matches: SlideFindMatch[] = [];
  if (!re) return { matches, truncated: false };
  const only = opts.scope === 'selection' ? new Set(opts.selectedElementIds ?? []) : undefined;
  for (const slideIndex of slidesInScope(deck, opts)) {
    const slide = deck.slides[slideIndex];
    const fields = slideSearchFields(slide, { includeNotes: opts.includeNotes, includeSlideTitles: opts.includeSlideTitles, onlyElementIds: only });
    for (let fieldIndex = 0; fieldIndex < fields.length; fieldIndex += 1) {
      const field = fields[fieldIndex];
      if (field.text === '') continue;
      for (const m of field.text.matchAll(re)) {
        if (matches.length >= cap) return { matches, truncated: true };
        const start = m.index ?? 0;
        const end = start + m[0].length;
        matches.push({
          slideId: slide.id, slideIndex, elementId: field.elementId, target: field.target,
          ...(field.cellRef ? { cellRef: field.cellRef } : {}),
          fieldIndex, start, end, text: m[0], context: makeContext(field.text, start, end),
        });
      }
    }
  }
  return { matches, truncated: false };
}

// ---------------------------------------------------------------------------------------------
// Navigation
// ---------------------------------------------------------------------------------------------

export interface MatchPosition { slideIndex: number; fieldIndex: number; start: number }

function comparePosition(a: MatchPosition, b: MatchPosition): number {
  return a.slideIndex - b.slideIndex || a.fieldIndex - b.fieldIndex || a.start - b.start;
}

/**
 * Index of the next (dir 1) / previous (dir -1) match relative to `active`, wrapping around; -1
 * when there are no matches. `active` may be a stale match or any position (e.g. the caret):
 * ordering is positional, so it keeps working after a replace/undo re-ran the search.
 * `inclusive` accepts a match located exactly at `active` (use while typing a new query).
 */
export function nextMatchIndex(matches: readonly MatchPosition[], active: MatchPosition | null | undefined, dir: 1 | -1 = 1, inclusive = false): number {
  const n = matches.length;
  if (n === 0) return -1;
  if (!active) return dir === 1 ? 0 : n - 1;
  if (dir === 1) {
    for (let i = 0; i < n; i += 1) {
      const c = comparePosition(matches[i], active);
      if (c > 0 || (inclusive && c === 0)) return i;
    }
    return 0;
  }
  for (let i = n - 1; i >= 0; i -= 1) {
    const c = comparePosition(matches[i], active);
    if (c < 0 || (inclusive && c === 0)) return i;
  }
  return n - 1;
}

export function nextMatch(matches: readonly SlideFindMatch[], active: MatchPosition | null | undefined, dir: 1 | -1 = 1, inclusive = false): SlideFindMatch | null {
  const i = nextMatchIndex(matches, active, dir, inclusive);
  return i < 0 ? null : matches[i];
}
