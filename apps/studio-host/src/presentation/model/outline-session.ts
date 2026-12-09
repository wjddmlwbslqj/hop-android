/**
 * Working copy of the outline panel (pure helpers). The panel edits a row list that may contain things the deck cannot
 * hold (a freshly created, still empty bullet); `commitOutlineRows` projects it onto the deck and re-binds the rows to
 * the identities the deck now has, so a second commit never duplicates the slides / paragraphs created by the first.
 */
import {
  applyOutlineEdits,
  flattenDeckToOutline,
  type ApplyOutlineResult,
  type OutlineRow,
} from './slide-outline-model';
import type { PresentationDeck } from './slide-model';
import { collapseWhitespace } from './slide-text';

const isTitleRow = (row: OutlineRow): boolean => row.kind === 'title' || row.level <= 0;

/** Slide id that owns row `index` (nearest title row at or above it); null for rows of a slide that is not in the deck yet. */
export function slideIdOfRow(rows: readonly OutlineRow[], index: number): string | null {
  for (let i = Math.min(index, rows.length - 1); i >= 0; i -= 1) {
    if (isTitleRow(rows[i])) return rows[i].slideId;
  }
  return null;
}

/** Owning slide id of every row (see `slideIdOfRow`), computed in one pass. */
export function ownerSlideIds(rows: readonly OutlineRow[]): Array<string | null> {
  let owner: string | null = null;
  return rows.map((row) => {
    if (isTitleRow(row)) owner = row.slideId;
    return owner;
  });
}

/** 1-based slide number of row `index` (counts title rows up to and including the owning one). */
export function slideNumberOfRow(rows: readonly OutlineRow[], index: number): number {
  let n = 0;
  for (let i = 0; i <= Math.min(index, rows.length - 1); i += 1) if (isTitleRow(rows[i])) n += 1;
  return Math.max(1, n);
}

/** Index of the title row of slide `slideId`; -1 when it is not in the list. */
export function titleIndexOfSlide(rows: readonly OutlineRow[], slideId: string): number {
  return rows.findIndex((row) => isTitleRow(row) && row.slideId === slideId);
}

/**
 * Re-binds the editor's rows to a freshly flattened deck: identity fields (`key`, `slideId`, `elementId`,
 * `paragraphIndex`, `kind`) come from the deck, the text stays exactly what the user typed. Body rows that collapse to
 * nothing are not representable in a deck and stay loose. Returns null when the two lists no longer correspond (the
 * deck re-ordered or re-assigned something): the caller then adopts the deck's rows.
 */
export function alignRowsAfterApply(working: readonly OutlineRow[], flat: readonly OutlineRow[]): OutlineRow[] | null {
  const out: OutlineRow[] = [];
  let f = 0;
  for (const row of working) {
    const title = isTitleRow(row);
    const text = collapseWhitespace(row.text);
    if (!title && text === '') {
      out.push(row);
      continue;
    }
    const match = flat[f];
    if (!match || isTitleRow(match) !== title) return null;
    if (!title && (match.text !== text || match.level !== row.level)) return null;
    out.push({ ...match, text: row.text });
    f += 1;
  }
  return f === flat.length ? out : null;
}

export interface OutlineCommit {
  applied: ApplyOutlineResult;
  /** the working rows to keep editing (re-bound), or the deck's own rows when `rebuilt` */
  rows: OutlineRow[];
  /** true when the editor's rows could not be re-bound and were replaced by the deck's outline */
  rebuilt: boolean;
}

export function commitOutlineRows(deck: PresentationDeck, rows: readonly OutlineRow[], lang: 'ko' | 'en'): OutlineCommit {
  const applied = applyOutlineEdits(deck, rows, { lang });
  if (applied.rejected) return { applied, rows: flattenDeckToOutline(deck), rebuilt: true };
  const flat = flattenDeckToOutline(applied.deck);
  const aligned = alignRowsAfterApply(rows, flat);
  return { applied, rows: aligned ?? flat, rebuilt: aligned === null };
}

/** True when two row lists render identically (same keys, kinds, levels, texts and owners). */
export function sameOutlineRows(a: readonly OutlineRow[], b: readonly OutlineRow[]): boolean {
  return a.length === b.length && a.every((row, i) => {
    const o = b[i];
    return row.key === o.key && row.kind === o.kind && row.level === o.level && row.text === o.text && row.slideId === o.slideId;
  });
}
