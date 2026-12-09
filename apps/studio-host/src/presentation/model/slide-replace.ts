/**
 * Replace planning for deck find/replace (pure, immutable). Public facade: `slide-find.ts`.
 *
 * - The input deck is never mutated. The returned deck shares every untouched slide/element with
 *   the input (structural sharing) - treat decks as immutable values, or clone before editing.
 * - When nothing was replaced `plan.deck === deck` (same reference) so the host can skip an undo step.
 * - Matches are re-verified against the current text ("stale" matches are skipped, never guessed).
 *
 * Runs: a replacement inside one run keeps that run's formatting. When a match spans several runs
 * the replacement text goes into the FIRST overlapped run (so it takes that run's formatting), the
 * overlapped characters are removed from the following runs, and runs that become empty are dropped
 * (a paragraph always keeps at least one run). Text before/after the match keeps its own run format.
 *
 * Replacement text never introduces line breaks into paragraphs, cells or chart labels (CR/LF become
 * a space); speaker notes keep them.
 */
import type { PresentationDeck, Slide, SlideElement, TextParagraph, TextRun } from './slide-model';
import {
  findInDeck, HARD_MAX_MATCHES, isMirroredSlideTitle, targetKey, type FindOptions, type FindTarget, type SlideFindMatch,
} from './slide-find-core';
import { collapseWhitespace, deriveSlideTitle, paragraphText } from './slide-text';

export interface ReplacePlan {
  deck: PresentationDeck;
  /** Occurrences replaced. */
  count: number;
  /** Matches ignored because the text changed since they were found. */
  skipped: number;
  changedSlideIds: string[];
  /** Replace-all only: the search hit the safety cap, some occurrences were not touched. */
  truncated: boolean;
}

interface Edit { start: number; end: number; text: string }
interface FieldEdits { target: FindTarget; edits: Edit[] }

export function applyEditsToString(text: string, edits: readonly Edit[]): string {
  let out = text;
  for (const e of [...edits].sort((a, b) => b.start - a.start)) {
    out = out.slice(0, e.start) + e.text + out.slice(e.end);
  }
  return out;
}

/** Applies one edit (offsets relative to the concatenated run text) keeping run formatting. */
export function spliceRuns(runs: readonly TextRun[], start: number, end: number, replacement: string): TextRun[] {
  const out: TextRun[] = [];
  let pos = 0;
  let owner = -1;
  for (const run of runs) {
    const runStart = pos;
    const runEnd = pos + run.text.length;
    pos = runEnd;
    if (owner < 0 && start < runEnd) {
      owner = out.length;
      const tail = end <= runEnd ? run.text.slice(end - runStart) : '';
      out.push({ ...run, text: run.text.slice(0, start - runStart) + replacement + tail });
    } else if (owner >= 0 && runStart < end) {
      const rest = run.text.slice(Math.max(0, end - runStart));
      out.push({ ...run, text: rest });
    } else {
      out.push({ ...run });
    }
  }
  if (owner < 0) return runs.map((r) => ({ ...r }));
  const kept = out.filter((r, i) => r.text !== '' || (i === owner && out.every((o) => o.text === '')));
  return kept.length > 0 ? kept : [{ ...out[owner], text: '' }];
}

function applyToParagraph(p: TextParagraph, edits: readonly Edit[]): TextParagraph {
  let runs: TextRun[] = p.runs;
  for (const e of [...edits].sort((a, b) => b.start - a.start)) runs = spliceRuns(runs, e.start, e.end, e.text);
  return { ...p, runs };
}

function updateElement(el: SlideElement, fields: FieldEdits[]): SlideElement {
  if (el.kind === 'text' || el.kind === 'shape') {
    const paragraphs = el.paragraphs.slice();
    for (const f of fields) {
      if (f.target.kind === 'paragraph' && paragraphs[f.target.paragraph]) {
        paragraphs[f.target.paragraph] = applyToParagraph(paragraphs[f.target.paragraph], f.edits);
      }
    }
    return { ...el, paragraphs };
  }
  if (el.kind === 'table') {
    const rows = el.rows.map((r) => ({ ...r, cells: r.cells.slice() }));
    for (const f of fields) {
      if (f.target.kind !== 'cell') continue;
      const cell = rows[f.target.row]?.cells[f.target.col];
      if (cell) rows[f.target.row].cells[f.target.col] = { ...cell, text: applyEditsToString(cell.text, f.edits) };
    }
    return { ...el, rows };
  }
  if (el.kind === 'chart') return updateChart(el, fields);
  return el;
}

function updateChart(el: Extract<SlideElement, { kind: 'chart' }>, fields: FieldEdits[]): SlideElement {
  const categories = el.categories.slice();
  const series = el.series.map((s) => ({ ...s }));
  let title = el.title;
  for (const f of fields) {
    const t = f.target;
    if (t.kind === 'chartTitle') title = applyEditsToString(title, f.edits);
    else if (t.kind === 'chartCategory' && t.index < categories.length) categories[t.index] = applyEditsToString(categories[t.index], f.edits);
    else if (t.kind === 'chartSeries' && series[t.index]) series[t.index].name = applyEditsToString(series[t.index].name, f.edits);
  }
  return { ...el, title, categories, series };
}

function currentText(slide: Slide, target: FindTarget): string | null {
  if (target.kind === 'slideTitle') return slide.title ?? '';
  if (target.kind === 'notes') return slide.notes ?? '';
  const el = slide.elements.find((e) => e.id === target.elementId);
  if (!el) return null;
  switch (target.kind) {
    case 'paragraph':
      return el.kind === 'text' || el.kind === 'shape' ? (el.paragraphs[target.paragraph] ? paragraphText(el.paragraphs[target.paragraph]) : null) : null;
    case 'cell': return el.kind === 'table' ? (el.rows[target.row]?.cells[target.col]?.text ?? null) : null;
    case 'chartTitle': return el.kind === 'chart' ? el.title : null;
    case 'chartCategory': return el.kind === 'chart' ? (el.categories[target.index] ?? null) : null;
    default: return el.kind === 'chart' ? (el.series[target.index]?.name ?? null) : null;
  }
}

/** Replaces one slide's matches; returns null when nothing applied. */
function replaceInSlide(slide: Slide, matches: readonly SlideFindMatch[], replacement: string): { slide: Slide; count: number; skipped: number } | null {
  const fields = new Map<string, FieldEdits>();
  let skipped = 0;
  for (const m of matches) {
    const text = currentText(slide, m.target);
    if (text === null || text.slice(m.start, m.end) !== m.text) { skipped += 1; continue; }
    const key = targetKey(m.target);
    const entry = fields.get(key) ?? { target: m.target, edits: [] };
    const overlaps = entry.edits.some((e) => m.start < e.end && e.start < m.end);
    if (overlaps) { skipped += 1; continue; }
    entry.edits.push({ start: m.start, end: m.end, text: m.target.kind === 'notes' ? replacement : replacement.replace(/\r\n|\r|\n/g, ' ') });
    fields.set(key, entry);
  }
  const count = [...fields.values()].reduce((n, f) => n + f.edits.length, 0);
  if (count === 0) return skipped > 0 ? { slide, count: 0, skipped } : null;

  const byElement = new Map<string, FieldEdits[]>();
  let next: Slide = slide;
  for (const f of fields.values()) {
    if (f.target.kind === 'slideTitle') next = { ...next, title: applyEditsToString(next.title, f.edits) };
    else if (f.target.kind === 'notes') next = { ...next, notes: applyEditsToString(next.notes, f.edits) };
    else byElement.set(f.target.elementId, [...(byElement.get(f.target.elementId) ?? []), f]);
  }
  if (byElement.size > 0) {
    next = { ...next, elements: next.elements.map((el) => (byElement.has(el.id) ? updateElement(el, byElement.get(el.id)!) : el)) };
  }
  return { slide: syncMirroredTitle(slide, next), count, skipped };
}

/** Keeps the Slide.title label equal to the visible title element after that element was edited. */
function syncMirroredTitle(before: Slide, after: Slide): Slide {
  if (!isMirroredSlideTitle(before)) return after;
  const derived = deriveSlideTitle(after);
  return derived !== '' && collapseWhitespace(after.title) !== derived ? { ...after, title: derived } : after;
}

/** Replaces exactly the given matches (e.g. the active one, or all matches of the last search). */
export function planReplace(deck: PresentationDeck, matches: readonly SlideFindMatch[], replacement: string): ReplacePlan {
  const bySlide = new Map<string, SlideFindMatch[]>();
  for (const m of matches) bySlide.set(m.slideId, [...(bySlide.get(m.slideId) ?? []), m]);
  const changed = new Map<string, Slide>();
  let count = 0;
  let skipped = 0;
  for (const slide of deck.slides) {
    const list = bySlide.get(slide.id);
    if (!list) continue;
    const res = replaceInSlide(slide, list, replacement);
    if (!res) continue;
    skipped += res.skipped;
    if (res.count > 0) { count += res.count; changed.set(slide.id, res.slide); }
  }
  const known = new Set(deck.slides.map((s) => s.id));
  skipped += matches.filter((m) => !known.has(m.slideId)).length;
  if (count === 0) return { deck, count: 0, skipped, changedSlideIds: [], truncated: false };
  const slides = deck.slides.map((s) => changed.get(s.id) ?? s);
  return { deck: { ...deck, slides }, count, skipped, changedSlideIds: [...changed.keys()], truncated: false };
}

/** Replace all occurrences of `query` honouring the same options/scope as `findInDeck`. */
export function planReplaceAll(deck: PresentationDeck, query: string, options: FindOptions, replacement: string): ReplacePlan {
  const found = findInDeck(deck, query, { ...options, maxMatches: HARD_MAX_MATCHES });
  const plan = planReplace(deck, found.matches, replacement);
  return { ...plan, truncated: found.truncated };
}
