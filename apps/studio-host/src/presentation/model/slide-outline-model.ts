/**
 * Slide outline (pure): a flat, editable list of rows for the side outline panel.
 *
 *   kind 'title'   level 0    a slide (its headline)                       key `slide:<slideId>`
 *   kind 'bullet'  level 1..9 a bulleted/numbered paragraph of a text box  key `<slideId>/<elementId>/<paragraphIndex>`
 *   kind 'text'    level 1..9 a paragraph without bullet (subtitle, ...)   (level = 1 + TextParagraph.level)
 *   kind 'notes'   level 1    the speaker notes (only with includeNotes)   key `notes:<slideId>`; text keeps its line breaks
 *
 * `flattenDeckToOutline` reads a deck; `applyOutlineEdits` writes an edited row list back:
 *  - rows are matched to slides / paragraphs by `slideId` / `elementId` + `paragraphIndex`; others are new
 *  - new level-0 rows create slides (factory layout, title + bullets); level-0 rows that disappear
 *    delete their slide (their bullets, if still present, move to the previous slide)
 *  - slides are re-ordered by row order; shapes, tables, charts, pictures, animations and the formatting
 *    of untouched paragraphs are preserved; blank paragraphs and non-outline text keep their position
 *  - a 'notes' row sets `Slide.notes` (only when `includeNotes`; a slide without a notes row keeps its notes)
 *  - unchanged input returns the SAME deck object (cheap undo snapshots)
 * Text shown in a title/bullet/text row is whitespace-collapsed, so editing a paragraph that contained
 * manual line breaks joins its lines. Text in shapes is not part of the outline.
 * Row-list editing (Enter / Tab / Shift+Tab / Backspace / move) lives in `slide-outline-edit.ts`.
 */
import { buildDraftSlide, createBodyElement } from './deck-draft-build';
import type { PresentationDeck, Slide, TextElement } from './slide-model';
import { MAX_PARAGRAPH_LEVEL, paragraphLevelOf, rebuildTextElement, rewriteTitle, titleHostOf } from './slide-outline-rebuild';
import { collapseWhitespace, describeSlideTitle, findTitleElement, paragraphText, readingOrder } from './slide-text';

export const MAX_OUTLINE_LEVEL = MAX_PARAGRAPH_LEVEL + 1;
const MAX_NOTES_CHARS = 100_000;

export type OutlineRowKind = 'title' | 'bullet' | 'text' | 'notes';

export interface OutlineRow {
  /** Stable identity for UI keys (and for matching unchanged rows). */
  key: string;
  kind: OutlineRowKind;
  /** 0 = slide, 1..9 = bullet depth (notes rows: 1). */
  level: number;
  text: string;
  /** The slide this row belongs to; null for rows created in the editor. */
  slideId: string | null;
  /** Source paragraph (body rows read from the deck); absent for new rows. */
  elementId?: string;
  paragraphIndex?: number;
}

export interface OutlineOptions {
  /** Add one 'notes' row (possibly with empty text) at the end of every slide. Default false. */
  includeNotes?: boolean;
}

export function normalizeNotesText(text: string | undefined): string {
  // eslint-disable-next-line no-control-regex
  return (text ?? '').replace(/\r\n?/g, '\n').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/g, '').slice(0, MAX_NOTES_CHARS);
}

export function flattenDeckToOutline(deck: PresentationDeck, options: OutlineOptions = {}): OutlineRow[] {
  const rows: OutlineRow[] = [];
  for (const slide of deck.slides) {
    rows.push({ key: `slide:${slide.id}`, kind: 'title', level: 0, text: describeSlideTitle(slide).text, slideId: slide.id });
    const host = titleHostOf(slide);
    const titleEl = findTitleElement(slide);
    for (const el of readingOrder(slide.elements)) {
      if (el.kind !== 'text' || el.id === titleEl?.id) continue;
      const pinned = host?.pinned && host.element.id === el.id ? host.paragraphIndex : -1;
      el.paragraphs.forEach((p, i) => {
        const text = collapseWhitespace(paragraphText(p));
        if (text === '' || i === pinned) return;
        rows.push({
          key: `${slide.id}/${el.id}/${i}`, kind: p.bullet && p.bullet !== 'none' ? 'bullet' : 'text', slideId: slide.id,
          elementId: el.id, paragraphIndex: i, level: 1 + Math.max(0, Math.min(MAX_PARAGRAPH_LEVEL, Math.trunc(p.level ?? 0))), text,
        });
      });
    }
    if (options.includeNotes) {
      rows.push({ key: `notes:${slide.id}`, kind: 'notes', level: 1, text: normalizeNotesText(slide.notes), slideId: slide.id });
    }
  }
  return rows;
}

export interface ApplyOutlineOptions extends OutlineOptions { lang: 'ko' | 'en' }

export interface ApplyOutlineResult {
  deck: PresentationDeck;
  changed: boolean;
  createdSlideIds: string[];
  removedSlideIds: string[];
  /** 'empty': the outline had no slide row; the deck is returned untouched. */
  rejected?: 'empty';
}

interface Group { slideId: string | null; title: string; body: OutlineRow[]; notes: string | null }

function sameRow(a: OutlineRow, b: OutlineRow): boolean {
  return a.key === b.key && a.kind === b.kind && a.level === b.level && a.text === b.text && a.slideId === b.slideId
    && a.elementId === b.elementId && a.paragraphIndex === b.paragraphIndex;
}

function groupRows(rows: readonly OutlineRow[], known: ReadonlySet<string>): Group[] {
  const groups: Group[] = [];
  const seen = new Set<string>();
  const notesRows: Array<{ row: OutlineRow; at: number }> = [];
  for (const row of rows) {
    if (row.kind === 'title' || row.level <= 0) {
      const id = row.slideId && known.has(row.slideId) && !seen.has(row.slideId) ? row.slideId : null;
      if (id) seen.add(id);
      groups.push({ slideId: id, title: collapseWhitespace(row.text), body: [], notes: null });
      continue;
    }
    if (groups.length === 0) groups.push({ slideId: null, title: '', body: [], notes: null });
    if (row.kind === 'notes') { notesRows.push({ row, at: groups.length - 1 }); continue; }
    const text = collapseWhitespace(row.text);
    if (text !== '') groups[groups.length - 1].body.push({ ...row, text, level: Math.max(1, Math.min(MAX_OUTLINE_LEVEL, Math.trunc(row.level))) });
  }
  // A notes row of an existing slide follows its slideId (not its position); of a new slide, its position.
  for (const { row, at } of notesRows) {
    const target = row.slideId === null ? groups[at] : groups.find((g) => g.slideId === row.slideId);
    if (target) target.notes = normalizeNotesText(row.text);
  }
  return groups;
}

/** Assigns every body row to one of the slide's text boxes (loose rows follow their neighbours). */
function assignRows(rows: readonly OutlineRow[], elementIds: ReadonlySet<string>, primary: string | null): Map<string, OutlineRow[]> {
  const owner = rows.map((r) => (r.elementId && elementIds.has(r.elementId) ? r.elementId : null));
  let current: string | null = owner.find((o) => o !== null) ?? primary;
  const out = new Map<string, OutlineRow[]>();
  rows.forEach((row, i) => {
    current = owner[i] ?? current;
    if (current === null) return;
    out.set(current, [...(out.get(current) ?? []), row]);
  });
  return out;
}

/** Sets each factory-made bullet paragraph to the exact depth of its row (the draft only knows 0/1). */
function withRowLevels(el: TextElement, rows: readonly OutlineRow[]): TextElement {
  return {
    ...el,
    paragraphs: el.paragraphs.map((p, i) => {
      const { level: _drop, ...rest } = p; // eslint-disable-line @typescript-eslint/no-unused-vars
      const level = rows[i] ? paragraphLevelOf(rows[i]) : 0;
      return level > 0 ? { ...rest, level } : rest;
    }),
  };
}

function bulletsOf(rows: readonly OutlineRow[]): Array<{ text: string; level: 0 | 1 }> {
  return rows.map((r) => ({ text: r.text, level: r.level > 1 ? 1 : 0 }));
}

function updateSlide(deck: PresentationDeck, slide: Slide, group: Group, options: ApplyOutlineOptions): Slide {
  const host = titleHostOf(slide);
  const titleEl = findTitleElement(slide);
  let next = rewriteTitle(slide, group.title);
  const bodyEls = readingOrder(next.elements).filter((e): e is TextElement => e.kind === 'text' && e.id !== titleEl?.id);
  const ids = new Set(bodyEls.map((e) => e.id));
  const assigned = assignRows(group.body, ids, bodyEls[0]?.id ?? null);
  const elements = next.elements.map((e) => {
    if (e.kind !== 'text' || !ids.has(e.id)) return e;
    const pinned = host?.pinned && host.element.id === e.id ? new Set([host.paragraphIndex]) : new Set<number>();
    return rebuildTextElement(e, assigned.get(e.id) ?? [], pinned);
  });
  if (bodyEls.length === 0) {
    const z = Math.max(0, ...next.elements.map((e) => e.zIndex)) + 1;
    const created = createBodyElement(deck, options.lang, bulletsOf(group.body), z);
    if (created) elements.push(withRowLevels(created, group.body));
  }
  if (elements.length !== next.elements.length || elements.some((e, i) => e !== next.elements[i])) next = { ...next, elements };
  if (options.includeNotes && group.notes !== null && group.notes !== normalizeNotesText(next.notes)) next = { ...next, notes: group.notes };
  return next;
}

function createSlide(deck: PresentationDeck, group: Group, options: ApplyOutlineOptions): Slide {
  const notes = options.includeNotes && group.notes !== null ? group.notes : '';
  const slide = buildDraftSlide({ kind: 'content', title: group.title, subtitle: '', bullets: bulletsOf(group.body), notes, sourceIndex: -1 }, deck, options.lang);
  const body = group.body.length > 0 ? slide.elements.filter((e): e is TextElement => e.kind === 'text')[1] : undefined;
  return body ? { ...slide, elements: slide.elements.map((e) => (e.id === body.id ? withRowLevels(body, group.body) : e)) } : slide;
}

export function applyOutlineEdits(deck: PresentationDeck, rows: readonly OutlineRow[], options: ApplyOutlineOptions): ApplyOutlineResult {
  const unchanged: ApplyOutlineResult = { deck, changed: false, createdSlideIds: [], removedSlideIds: [] };
  const baseline = flattenDeckToOutline(deck, options);
  if (baseline.length === rows.length && baseline.every((b, i) => sameRow(b, rows[i]))) return unchanged;
  const byId = new Map(deck.slides.map((s) => [s.id, s]));
  const groups = groupRows(rows, new Set(byId.keys()));
  if (groups.length === 0) return { ...unchanged, rejected: 'empty' };
  const created: string[] = [];
  const slides = groups.map((g) => {
    const existing = g.slideId ? byId.get(g.slideId) : undefined;
    if (existing) return updateSlide(deck, existing, g, options);
    const slide = createSlide(deck, g, options);
    created.push(slide.id);
    return slide;
  });
  const kept = new Set(slides.map((s) => s.id));
  const activeId = deck.slides[deck.activeSlideIndex]?.id;
  const activeIndex = Math.max(0, activeId ? slides.findIndex((s) => s.id === activeId) : 0);
  if (slides.length === deck.slides.length && slides.every((s, i) => s === deck.slides[i])) return unchanged;
  return {
    deck: { ...deck, slides, activeSlideIndex: Math.min(activeIndex, slides.length - 1) },
    changed: true,
    createdSlideIds: created,
    removedSlideIds: deck.slides.filter((s) => !kept.has(s.id)).map((s) => s.id),
  };
}
