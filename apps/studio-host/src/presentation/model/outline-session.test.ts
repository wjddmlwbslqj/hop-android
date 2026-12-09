import { describe, expect, it } from 'vitest';
import { sampleDeck } from '../test-support/deck-fixtures';
import {
  alignRowsAfterApply,
  commitOutlineRows,
  ownerSlideIds,
  sameOutlineRows,
  slideIdOfRow,
  slideNumberOfRow,
  titleIndexOfSlide,
} from './outline-session';
import { outlineEnter, outlineIndent, outlineSetText } from './slide-outline-edit';
import { flattenDeckToOutline, type OutlineRow } from './slide-outline-model';

const texts = (rows: readonly OutlineRow[]) => rows.map((r) => `${r.level}:${r.text}`);
let n = 0;
const key = (): string => `new:t${(n += 1)}`;

describe('row selection / focus mapping', () => {
  const rows = flattenDeckToOutline(sampleDeck());

  it('maps rows to their owning slide and numbers', () => {
    const owners = ownerSlideIds(rows);
    expect(owners.filter((o) => o === 's2')).toHaveLength(rows.filter((r) => r.slideId === 's2').length);
    const idx = rows.findIndex((r) => r.slideId === 's2' && r.kind === 'bullet');
    expect(slideIdOfRow(rows, idx)).toBe('s2');
    expect(slideNumberOfRow(rows, idx)).toBe(2);
    expect(slideNumberOfRow(rows, 0)).toBe(1);
    expect(titleIndexOfSlide(rows, 's3')).toBe(rows.findIndex((r) => r.key === 'slide:s3'));
    expect(titleIndexOfSlide(rows, 'nope')).toBe(-1);
  });

  it('rows of a slide that is not in the deck yet have no slide id', () => {
    const lastBullet = rows.map((r) => r.slideId === 's2' && r.kind === 'bullet').lastIndexOf(true);
    const edited = outlineEnter(rows, lastBullet, undefined, key).rows;
    const added = edited[lastBullet + 1];
    expect(added.slideId).toBeNull();
    expect(slideIdOfRow(edited, lastBullet + 1)).toBe('s2'); // a new bullet belongs to the slide above
    const withNewSlide = [...rows, { key: 'x', kind: 'title' as const, level: 0, text: 'New', slideId: null }, { key: 'y', kind: 'bullet' as const, level: 1, text: 'b', slideId: null }];
    expect(slideIdOfRow(withNewSlide, withNewSlide.length - 1)).toBeNull();
  });

  it('handles empty lists and out-of-range indices', () => {
    expect(slideIdOfRow([], 0)).toBeNull();
    expect(ownerSlideIds([])).toEqual([]);
    expect(slideNumberOfRow([], 3)).toBe(1);
  });
});

describe('commitOutlineRows (one batch -> one deck, rows re-bound)', () => {
  it('applies typed text and keeps the deck object shared when nothing changes', () => {
    const deck = sampleDeck();
    const rows = flattenDeckToOutline(deck);
    const same = commitOutlineRows(deck, rows, 'ko');
    expect(same.applied.changed).toBe(false);
    expect(same.applied.deck).toBe(deck);
    expect(same.rebuilt).toBe(false);
    expect(same.rows.map((r) => r.key)).toEqual(rows.map((r) => r.key));
  });

  it('a burst of edits (type + Enter + type + Tab) becomes ONE new deck with the new slide', () => {
    const deck = sampleDeck();
    let rows = flattenDeckToOutline(deck);
    const last = rows.map((r) => r.slideId === 's2' && r.kind === 'bullet').lastIndexOf(true);
    rows = outlineSetText(rows, 0, '새 표지').rows;
    rows = outlineEnter(rows, last, undefined, key).rows; // new bullet below the last bullet of slide 2
    rows = outlineSetText(rows, last + 1, '추가 항목').rows;
    const commit = commitOutlineRows(deck, rows, 'ko');
    expect(commit.applied.changed).toBe(true);
    expect(commit.applied.deck).not.toBe(deck);
    expect(flattenDeckToOutline(commit.applied.deck)[0].text).toBe('새 표지');
    expect(flattenDeckToOutline(commit.applied.deck).map((r) => r.text)).toContain('추가 항목');
    expect(commit.rebuilt).toBe(false);
    // re-bound rows: the typed row now has the deck's identity and a second commit changes nothing (no duplicates)
    expect(commit.rows[last + 1].elementId).toBeTruthy();
    const again = commitOutlineRows(commit.applied.deck, commit.rows, 'ko');
    expect(again.applied.changed).toBe(false);
  });

  it('typing a new slide title creates ONE slide and the next commit does not create it again', () => {
    const deck = sampleDeck();
    let rows = flattenDeckToOutline(deck);
    rows = outlineEnter(rows, 0, 99, key).rows; // end of the first title -> new slide row after slide 1
    const newTitleIndex = rows.findIndex((r) => r.slideId === null && r.kind === 'title');
    rows = outlineSetText(rows, newTitleIndex, '새 슬라이드 제목').rows;
    const first = commitOutlineRows(deck, rows, 'ko');
    expect(first.applied.createdSlideIds).toHaveLength(1);
    expect(first.applied.deck.slides).toHaveLength(deck.slides.length + 1);
    const created = first.rows.find((r) => r.text === '새 슬라이드 제목');
    expect(created?.slideId).toBe(first.applied.createdSlideIds[0]);
    const second = commitOutlineRows(first.applied.deck, first.rows, 'ko');
    expect(second.applied.changed).toBe(false);
    expect(second.applied.deck.slides).toHaveLength(deck.slides.length + 1);
  });

  it('keeps a still-empty bullet in the editor (not representable in the deck) without dropping it', () => {
    const deck = sampleDeck();
    let rows = flattenDeckToOutline(deck);
    const idx = rows.findIndex((r) => r.slideId === 's2' && r.kind === 'bullet');
    rows = outlineEnter(rows, idx, 99, key).rows;
    const commit = commitOutlineRows(deck, rows, 'ko');
    expect(commit.applied.changed).toBe(false);
    expect(commit.rows).toHaveLength(rows.length);
    expect(commit.rows[idx + 1].text).toBe('');
    // typing into it later reaches the deck
    const typed = outlineSetText(commit.rows, idx + 1, '채워 넣음').rows;
    const filled = commitOutlineRows(deck, typed, 'ko');
    expect(filled.applied.changed).toBe(true);
    expect(flattenDeckToOutline(filled.applied.deck).map((r) => r.text)).toContain('채워 넣음');
  });

  it('indent then commit stores the paragraph level', () => {
    const deck = sampleDeck();
    let rows = flattenDeckToOutline(deck);
    const idx = rows.findIndex((r) => r.slideId === 's2' && r.kind === 'bullet') + 1;
    rows = outlineIndent(rows, idx).rows;
    const commit = commitOutlineRows(deck, rows, 'ko');
    expect(commit.applied.changed).toBe(true);
    expect(flattenDeckToOutline(commit.applied.deck)[idx].level).toBe(2);
  });

  it('rejects an outline without any slide row and returns the deck rows', () => {
    const deck = sampleDeck();
    const commit = commitOutlineRows(deck, [], 'ko');
    expect(commit.applied.rejected).toBe('empty');
    expect(commit.applied.deck).toBe(deck);
    expect(commit.rebuilt).toBe(true);
    expect(commit.rows).toHaveLength(flattenDeckToOutline(deck).length);
  });

  it('keeps the user text verbatim (double spaces) while the deck holds the collapsed text', () => {
    const deck = sampleDeck();
    let rows = flattenDeckToOutline(deck);
    const idx = rows.findIndex((r) => r.slideId === 's2' && r.kind === 'bullet');
    rows = outlineSetText(rows, idx, '두  칸  공백 ').rows;
    const commit = commitOutlineRows(deck, rows, 'ko');
    expect(commit.rows[idx].text).toBe('두  칸  공백 ');
    expect(flattenDeckToOutline(commit.applied.deck)[idx].text).toBe('두 칸 공백');
    expect(commitOutlineRows(commit.applied.deck, commit.rows, 'ko').applied.changed).toBe(false);
  });
});

describe('alignRowsAfterApply', () => {
  it('returns null when the deck re-ordered or dropped rows (caller adopts the deck rows)', () => {
    const rows = flattenDeckToOutline(sampleDeck());
    expect(alignRowsAfterApply(rows, rows.slice(0, -1))).toBeNull();
    expect(alignRowsAfterApply(rows.slice(0, -1), rows)).toBeNull();
    const swapped = [...rows];
    [swapped[1], swapped[2]] = [swapped[2], swapped[1]];
    expect(alignRowsAfterApply(rows, swapped)).toBeNull();
  });

  it('sameOutlineRows compares keys, kinds, levels, texts and owners', () => {
    const rows = flattenDeckToOutline(sampleDeck());
    expect(sameOutlineRows(rows, flattenDeckToOutline(sampleDeck()))).toBe(true);
    expect(sameOutlineRows(rows, outlineSetText(rows, 1, 'x').rows)).toBe(false);
    expect(texts(rows).length).toBeGreaterThan(5);
  });
});
