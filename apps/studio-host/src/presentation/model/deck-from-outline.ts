/**
 * Document outline -> deck draft (pure). The caller (document workspace) flattens its document into
 * ordered `OutlineSourceItem`s; this module decides how many slides there are and what is on them.
 * `deck-draft-build.ts` turns the draft into a real `PresentationDeck`.
 *
 * Mapping:
 *  - exactly one level-1 heading and no explicit title  -> deck title (cover slide)
 *  - other level-1 headings                              -> section slide (+ a content slide when text follows)
 *  - level-2 heading                                     -> content slide
 *  - level-3+ heading                                    -> bold-ish first-level bullet, its text as level-1 bullets
 *  - paragraphs                                          -> one bullet per sentence (a list item of the document that
 *                                                           fits `maxBulletChars` stays whole); over-long sentences
 *                                                           are cut at clause breaks / spaces
 *  - text before the first heading                       -> "intro" slide titled `labels.intro`
 *  - a slide that would exceed `maxBullets`              -> continued on a new slide with the same title
 * Nothing is dropped except by `maxSlides` (then `truncated` is true). No user-visible words here.
 */
import { cleanText, collapseWhitespace, splitLongText, splitSentences, stripGlyphMarker } from './slide-text';

export type OutlineSourceItem =
  | { kind: 'heading'; level: number; text: string }
  | { kind: 'paragraph'; text: string; /** True when the document paragraph is already a list item. */ listed?: boolean; /** List nesting, 0 = top. */ level?: number };

export interface DraftBullet { text: string; level: 0 | 1 }

export interface DeckDraftSlide {
  kind: 'title' | 'section' | 'content';
  title: string;
  /** Subtitle of a cover slide, summary line of a section slide ('' = none). */
  subtitle: string;
  bullets: DraftBullet[];
  notes: string;
  /** Index into the source items of the heading that opened the slide (-1 = none). */
  sourceIndex: number;
}

export interface DeckDraft { title: string; slides: DeckDraftSlide[]; truncated: boolean }

export interface DeckDraftOptions {
  /** Deck title; default: the only level-1 heading, else ''. */
  title?: string;
  subtitle?: string;
  labels?: {
    /** Title of the slide that holds text found before the first heading. */
    intro?: string;
    /** Title of a continuation slide, default `"Title (2)"`. */
    continued?: (title: string, part: number) => string;
  };
  maxBullets?: number;
  maxBulletChars?: number;
  maxSlides?: number;
  /** Copy the original paragraph text into the speaker notes (default false). */
  notesFromBody?: boolean;
  /** Cover slide from the deck title (default true). */
  coverSlide?: boolean;
  /** Level-1 headings become section slides (default true). */
  sectionSlides?: boolean;
}

const clamp = (n: number | undefined, lo: number, hi: number, dflt: number): number =>
  (n !== undefined && Number.isFinite(n) ? Math.max(lo, Math.min(hi, Math.trunc(n))) : dflt);

interface Work { slide: DeckDraftSlide; optional: boolean; part: number; subHeading: boolean; baseTitle: string }

function newContent(title: string, sourceIndex: number, optional = false, part = 1, baseTitle = title): Work {
  return { slide: { kind: 'content', title, subtitle: '', bullets: [], notes: '', sourceIndex }, optional, part, subHeading: false, baseTitle };
}

function bulletsFor(text: string, listed: boolean, max: number): string[] {
  const clean = collapseWhitespace(listed ? stripGlyphMarker(text) : text);
  if (clean === '') return [];
  if (listed && clean.length <= max) return [clean];
  return splitSentences(clean).flatMap((s) => splitLongText(s, max));
}

function pickTitle(items: readonly OutlineSourceItem[], opts: DeckDraftOptions): { title: string; consumed: number } {
  const explicit = collapseWhitespace(opts.title ?? '');
  if (explicit !== '') return { title: explicit, consumed: -1 };
  const h1 = items.map((it, i) => ({ it, i })).filter(({ it }) => it.kind === 'heading' && Math.trunc(it.level) <= 1 && collapseWhitespace(it.text) !== '');
  return h1.length === 1 ? { title: collapseWhitespace((h1[0].it as { text: string }).text), consumed: h1[0].i } : { title: '', consumed: -1 };
}

interface Builder {
  slides: DeckDraftSlide[];
  truncated: boolean;
  cur: Work | null;
  push(slide: DeckDraftSlide): void;
  flush(): void;
  current(): Work;
  addBullet(text: string, level: 0 | 1): void;
}

function createBuilder(options: DeckDraftOptions, title: string, maxSlides: number, maxBullets: number): Builder {
  const b: Builder = {
    slides: [],
    truncated: false,
    cur: null,
    push(slide) {
      if (b.slides.length >= maxSlides) b.truncated = true;
      else b.slides.push(slide);
    },
    flush() {
      const c = b.cur;
      if (c && !(c.optional && c.slide.bullets.length === 0 && c.slide.notes === '')) b.push(c.slide);
      b.cur = null;
    },
    current() {
      if (!b.cur) b.cur = newContent(collapseWhitespace(options.labels?.intro ?? '') || title, -1);
      return b.cur;
    },
    addBullet(text, level) {
      let c = b.current();
      if (c.slide.bullets.length >= maxBullets) {
        const part = c.part + 1;
        const next = newContent(options.labels?.continued?.(c.baseTitle, part) ?? `${c.baseTitle} (${part})`, c.slide.sourceIndex, false, part, c.baseTitle);
        b.flush();
        b.cur = next;
        c = next;
      }
      c.slide.bullets.push({ text, level });
    },
  };
  return b;
}

function applyHeading(b: Builder, item: Extract<OutlineSourceItem, { kind: 'heading' }>, index: number, sections: boolean): void {
  const text = collapseWhitespace(item.text);
  const level = Math.max(1, Math.min(3, Math.trunc(item.level) || 1));
  if (text === '') return;
  if (level >= 3 && b.cur && !b.cur.optional) {
    b.addBullet(text, 0);
    if (b.cur) b.cur.subHeading = true;
    return;
  }
  b.flush();
  if (level === 1 && sections) {
    b.push({ kind: 'section', title: text, subtitle: '', bullets: [], notes: '', sourceIndex: index });
    b.cur = newContent(text, index, true);
  } else b.cur = newContent(text, index, false);
}

function applyParagraph(b: Builder, item: Extract<OutlineSourceItem, { kind: 'paragraph' }>, options: DeckDraftOptions, maxChars: number): void {
  const pieces = bulletsFor(item.text, item.listed === true, maxChars);
  if (pieces.length === 0) return;
  const level: 0 | 1 = (item.level ?? 0) > 0 || b.cur?.subHeading ? 1 : 0;
  const cur = b.current();
  if (options.notesFromBody) {
    const line = cleanText(item.text).trim();
    cur.slide.notes = cur.slide.notes ? `${cur.slide.notes}\n${line}` : line;
  }
  for (const piece of pieces) b.addBullet(piece, level);
}

export function buildDeckDraft(items: readonly OutlineSourceItem[], options: DeckDraftOptions = {}): DeckDraft {
  const maxChars = clamp(options.maxBulletChars, 20, 400, 110);
  const sections = options.sectionSlides ?? true;
  const { title, consumed } = pickTitle(items, options);
  const b = createBuilder(options, title, clamp(options.maxSlides, 1, 1000, 200), clamp(options.maxBullets, 1, 12, 6));
  if ((options.coverSlide ?? true) && title !== '') {
    b.push({ kind: 'title', title, subtitle: collapseWhitespace(options.subtitle ?? ''), bullets: [], notes: '', sourceIndex: consumed });
  }
  items.forEach((item, index) => {
    if (b.truncated || index === consumed) return;
    if (item.kind === 'heading') applyHeading(b, item, index, sections);
    else applyParagraph(b, item, options, maxChars);
  });
  b.flush();
  return { title, slides: b.slides, truncated: b.truncated };
}

// ---------------------------------------------------------------------------------------------
// Adapter for the "headings + paragraphs" shape (see host/wordcraft/headings-core.ts)
// ---------------------------------------------------------------------------------------------

export interface OutlineHeadingInput {
  level: number;
  text: string;
  /** Document position of the heading (any increasing number, e.g. its paragraph ordinal). Default: array order. */
  index?: number;
}

export interface OutlineParagraphInput {
  text: string;
  /** Index (into the `headings` array) of the heading this paragraph sits under; omit or -1 for text before the first heading. */
  headingIndex?: number;
  listed?: boolean;
  level?: number;
}

/** Interleaves headings and their paragraphs into the ordered item list `buildDeckDraft` consumes. */
export function outlineItemsFromHeadings(headings: readonly OutlineHeadingInput[], paragraphs: readonly OutlineParagraphInput[]): OutlineSourceItem[] {
  const order = headings.map((_h, i) => i).sort((a, b) => (headings[a].index ?? a) - (headings[b].index ?? b) || a - b);
  const owned = new Map<number, OutlineParagraphInput[]>();
  const orphans: OutlineParagraphInput[] = [];
  for (const p of paragraphs) {
    const h = p.headingIndex;
    if (h === undefined || !Number.isInteger(h) || h < 0 || h >= headings.length) orphans.push(p);
    else owned.set(h, [...(owned.get(h) ?? []), p]);
  }
  const toItem = (p: OutlineParagraphInput): OutlineSourceItem => ({ kind: 'paragraph', text: p.text, listed: p.listed, level: p.level });
  return [
    ...orphans.map(toItem),
    ...order.flatMap((i): OutlineSourceItem[] => [{ kind: 'heading', level: headings[i].level, text: headings[i].text }, ...(owned.get(i) ?? []).map(toItem)]),
  ];
}

/** `buildDeckDraft` for callers that have headings and paragraphs as separate lists. */
export function buildDeckDraftFromHeadings(
  headings: readonly OutlineHeadingInput[], paragraphs: readonly OutlineParagraphInput[], options: DeckDraftOptions = {},
): DeckDraft {
  return buildDeckDraft(outlineItemsFromHeadings(headings, paragraphs), options);
}
