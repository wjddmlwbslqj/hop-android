import { describe, expect, it } from 'vitest';
import { sampleDeck } from '../test-support/deck-fixtures';
import {
  blockEnd, groupBounds, normalizeLevels, outlineEnter, outlineIndent, outlineMove, outlineOutdent, outlineRemove,
  outlineRemoveSlide, outlineSetText,
} from './slide-outline-edit';
import { applyOutlineEdits, flattenDeckToOutline, type OutlineRow } from './slide-outline-model';

let n = 0;
const key = (): string => `k${(n += 1)}`;
const row = (kind: OutlineRow['kind'], level: number, text: string, slideId: string | null = null): OutlineRow => ({ key: `r:${text}`, kind, level, text, slideId });
const T = (text: string, id: string | null = null): OutlineRow => row('title', 0, text, id);
const B = (text: string, level = 1): OutlineRow => row('bullet', level, text);
const N = (text: string, id: string | null = null): OutlineRow => row('notes', 1, text, id);
const shape = (rows: readonly OutlineRow[]): string[] => rows.map((r) => `${r.kind === 'title' ? 'T' : r.kind === 'notes' ? 'N' : 'B'}${r.level}:${r.text}`);

const outline = (): OutlineRow[] => [T('A'), B('a1'), B('a1x', 2), B('a2'), N('na'), T('B'), B('b1'), N('nb')];

describe('structure helpers', () => {
  it('finds group and block bounds', () => {
    const rows = outline();
    expect(groupBounds(rows, 2)).toEqual({ start: 0, end: 5 });
    expect(groupBounds(rows, 5)).toEqual({ start: 5, end: 8 });
    expect(blockEnd(rows, 1)).toBe(3);
    expect(blockEnd(rows, 3)).toBe(4);
    expect(blockEnd(rows, 0)).toBe(5);
  });

  it('normalizeLevels clamps to previous + 1 per group and ignores notes', () => {
    const rows = [T('A'), B('x', 5), B('y', 9), B('z', 1), N('n'), T('B'), B('w', 3)];
    expect(shape(normalizeLevels(rows))).toEqual(['T0:A', 'B1:x', 'B2:y', 'B1:z', 'N1:n', 'T0:B', 'B1:w']);
    const ok = outline();
    expect(normalizeLevels(ok).every((r, i) => r === ok[i])).toBe(true);
  });
});

describe('Enter', () => {
  it('at the end of a bullet adds a sibling right below it', () => {
    const res = outlineEnter(outline(), 1, undefined, key);
    expect(res.changed).toBe(true);
    expect(shape(res.rows)).toEqual(['T0:A', 'B1:a1', 'B1:', 'B2:a1x', 'B1:a2', 'N1:na', 'T0:B', 'B1:b1', 'N1:nb']);
    expect(res.focus).toBe(2);
  });

  it('in the middle of a bullet splits the text (never inside a surrogate pair)', () => {
    const res = outlineEnter([T('A'), B('앞뒤')], 1, 1, key);
    expect(shape(res.rows)).toEqual(['T0:A', 'B1:앞', 'B1:뒤']);
    const emoji = outlineEnter([T('A'), B('a😀b')], 1, 2, key);
    expect(shape(emoji.rows).slice(1)).toEqual(['B1:a', 'B1:😀b']);
  });

  it('at the end of a title adds a new slide after the last row of that slide (notes included)', () => {
    const res = outlineEnter(outline(), 0, undefined, key);
    expect(shape(res.rows)).toEqual(['T0:A', 'B1:a1', 'B2:a1x', 'B1:a2', 'N1:na', 'T0:', 'T0:B', 'B1:b1', 'N1:nb']);
    expect(res.focus).toBe(5);
    expect(res.rows[5]).toMatchObject({ kind: 'title', slideId: null });
  });

  it('in the middle of a title moves the rest of the text to the new slide title', () => {
    const res = outlineEnter([T('가나다'), B('x')], 0, 1, key);
    expect(shape(res.rows)).toEqual(['T0:가', 'B1:x', 'T0:나다']);
  });

  it('on an empty bullet it outdents; at level 1 it turns the row into a new slide', () => {
    const deep = outlineEnter([T('A'), B('a'), B('', 2)], 2, 0, key);
    expect(shape(deep.rows)).toEqual(['T0:A', 'B1:a', 'B1:']);
    const top = outlineEnter([T('A'), B('a'), B(''), B('after')], 2, 0, key);
    expect(shape(top.rows)).toEqual(['T0:A', 'B1:a', 'T0:', 'B1:after']);
    expect(top.rows[2].kind).toBe('title');
  });

  it('ignores notes rows and bad indexes', () => {
    const rows = outline();
    expect(outlineEnter(rows, 4).changed).toBe(false);
    expect(outlineEnter(rows, 99).rows).toBe(rows);
    expect(outlineEnter([], 0).changed).toBe(false);
  });
});

describe('Tab / Shift+Tab', () => {
  it('indents a bullet with its sub-items but never deeper than previous + 1', () => {
    const rows = [T('A'), B('a1'), B('a2'), B('a2x', 2)];
    const res = outlineIndent(rows, 2);
    expect(shape(res.rows)).toEqual(['T0:A', 'B1:a1', 'B2:a2', 'B3:a2x']);
    expect(outlineIndent(rows, 1).changed).toBe(false);
    expect(outlineIndent(res.rows, 2).changed).toBe(false);
    expect(outlineIndent([T('A'), { ...B('deep', 9) }, B('x', 9)], 2).changed).toBe(false);
  });

  it('outdents a bullet with its sub-items; level 1 becomes a new slide taking the rest of the slide', () => {
    const rows = [T('A'), B('a1'), B('a1x', 2), B('a1y', 3), B('a2')];
    expect(shape(outlineOutdent(rows, 2, key).rows)).toEqual(['T0:A', 'B1:a1', 'B1:a1x', 'B2:a1y', 'B1:a2']);
    const promoted = outlineOutdent(rows, 1, key);
    expect(shape(promoted.rows)).toEqual(['T0:A', 'T0:a1', 'B1:a1x', 'B2:a1y', 'B1:a2']);
    expect(promoted.rows[1]).toMatchObject({ kind: 'title', slideId: null });
    expect(promoted.focus).toBe(1);
    expect(outlineOutdent(rows, 0).changed).toBe(false);
  });

  it('demotes a slide into a bullet of the previous slide, moving its children one level down', () => {
    const res = outlineIndent(outline(), 5);
    expect(shape(res.rows)).toEqual(['T0:A', 'B1:a1', 'B2:a1x', 'B1:a2', 'B1:B', 'B2:b1', 'N1:na\nnb']);
    expect(res.focus).toBe(4);
    expect(outlineIndent(outline(), 0).changed).toBe(false);
  });

  it('demoting a slide merges its notes into the previous slide notes', () => {
    const res = outlineIndent(outline(), 5);
    expect(res.rows.find((r) => r.kind === 'notes')?.text).toBe('na\nnb');
    const bare = outlineIndent([T('A'), B('a1'), T('B'), B('b1'), N('nb')], 2);
    expect(shape(bare.rows)).toEqual(['T0:A', 'B1:a1', 'B1:B', 'B2:b1']);
  });
});

describe('remove', () => {
  it('removes a bullet row and repairs levels', () => {
    const res = outlineRemove([T('A'), B('a1'), B('a1x', 2), B('a1y', 3)], 1);
    expect(shape(res.rows)).toEqual(['T0:A', 'B1:a1x', 'B2:a1y']);
    expect(res.focus).toBe(0);
  });

  it('removes a title row only: its bullets join the previous slide and its notes row goes away', () => {
    const res = outlineRemove(outline(), 5);
    expect(shape(res.rows)).toEqual(['T0:A', 'B1:a1', 'B2:a1x', 'B1:a2', 'N1:na', 'B1:b1']);
    expect(outlineRemove(outline(), 0).changed).toBe(false);
  });

  it('clears notes text instead of removing the row; removeSlide drops the whole slide but never the last', () => {
    const cleared = outlineRemove(outline(), 4);
    expect(cleared.rows[4]).toMatchObject({ kind: 'notes', text: '' });
    const gone = outlineRemoveSlide(outline(), 6);
    expect(shape(gone.rows)).toEqual(['T0:A', 'B1:a1', 'B2:a1x', 'B1:a2', 'N1:na']);
    expect(gone.focus).toBe(4);
    expect(outlineRemoveSlide([T('A'), B('x')], 1).changed).toBe(false);
  });

  it('outlineSetText is a no-op for identical text and keeps identity otherwise', () => {
    const rows = outline();
    expect(outlineSetText(rows, 1, 'a1').changed).toBe(false);
    const res = outlineSetText(rows, 1, '변경');
    expect(res.rows[1].text).toBe('변경');
    expect(rows[1].text).toBe('a1');
    expect(res.rows[2]).toBe(rows[2]);
  });
});

describe('move', () => {
  it('moves a bullet with its sub-items among siblings and stays inside its slide', () => {
    const rows = outline();
    const down = outlineMove(rows, 1, 1);
    expect(shape(down.rows)).toEqual(['T0:A', 'B1:a2', 'B1:a1', 'B2:a1x', 'N1:na', 'T0:B', 'B1:b1', 'N1:nb']);
    expect(down.focus).toBe(2);
    const up = outlineMove(down.rows, 2, -1);
    expect(shape(up.rows)).toEqual(shape(rows));
    expect(outlineMove(rows, 1, -1).changed).toBe(false);
    expect(outlineMove(rows, 3, 1).changed).toBe(false);
    expect(outlineMove(rows, 2, -1).changed).toBe(false);
  });

  it('moves a whole slide with its notes', () => {
    const rows = outline();
    const down = outlineMove(rows, 0, 1);
    expect(shape(down.rows)).toEqual(['T0:B', 'B1:b1', 'N1:nb', 'T0:A', 'B1:a1', 'B2:a1x', 'B1:a2', 'N1:na']);
    expect(down.focus).toBe(3);
    expect(shape(outlineMove(rows, 5, -1).rows)).toEqual(shape(down.rows));
    expect(outlineMove(rows, 5, 1).changed).toBe(false);
    expect(outlineMove(rows, 4, 1).changed).toBe(false);
  });
});

describe('round trip with applyOutlineEdits', () => {
  it('Enter on a title then typing creates a slide; the deck stays valid', () => {
    const deck = sampleDeck();
    const rows = flattenDeckToOutline(deck, { includeNotes: true });
    const at = rows.findIndex((r) => r.key === 'slide:s2');
    const entered = outlineEnter(rows, at, undefined, key);
    const typed = outlineSetText(entered.rows, entered.focus, '새 슬라이드 제목');
    const res = applyOutlineEdits(deck, typed.rows, { lang: 'ko', includeNotes: true });
    expect(res.deck.slides.map((s) => s.id).filter((id) => id.startsWith('s'))).toEqual(expect.arrayContaining(['s1', 's2', 's3']));
    expect(res.createdSlideIds).toHaveLength(1);
    expect(res.deck.slides.findIndex((s) => s.id === res.createdSlideIds[0])).toBe(2);
    expect(res.deck.slides[1].notes).toBe(deck.slides[1].notes);
  });

  it('demoting then undoing the structure by promoting gives the same slide count', () => {
    const deck = sampleDeck();
    const rows = flattenDeckToOutline(deck, { includeNotes: true });
    const demoted = outlineIndent(rows, rows.findIndex((r) => r.key === 'slide:s3'));
    const res = applyOutlineEdits(deck, demoted.rows, { lang: 'ko', includeNotes: true });
    expect(res.removedSlideIds).toEqual(['s3']);
    expect(res.deck.slides).toHaveLength(2);
    const again = outlineOutdent(demoted.rows, demoted.focus, key);
    expect(applyOutlineEdits(res.deck, again.rows, { lang: 'ko', includeNotes: true }).deck.slides).toHaveLength(3);
  });

  it('moving a slide with Alt+Down reorders the deck and keeps notes attached', () => {
    const deck = sampleDeck();
    const rows = flattenDeckToOutline(deck, { includeNotes: true });
    const moved = outlineMove(rows, rows.findIndex((r) => r.key === 'slide:s1'), 1);
    const res = applyOutlineEdits(deck, moved.rows, { lang: 'ko', includeNotes: true });
    expect(res.deck.slides.map((s) => s.id)).toEqual(['s2', 's1', 's3']);
    expect(res.deck.slides[1].notes).toBe(deck.slides[0].notes);
  });
});
