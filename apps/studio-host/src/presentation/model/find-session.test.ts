import { describe, expect, it } from 'vitest';
import { applyEditsToString, findInDeck } from './slide-find';
import {
  DEFAULT_SLIDE_FIND_SETTINGS,
  MAX_FIND_QUERY_CHARS,
  clampFindQuery,
  counterFor,
  describeMatchWhere,
  effectiveActive,
  elementIdToSelect,
  hitElementIds,
  matchPosition,
  pickMatch,
  planReplaceCurrent,
  planReplaceEverything,
  positionAfterReplace,
  positionBeforeSlide,
  searchDeck,
  toFindOptions,
  type FindContext,
  type SlideFindSettings,
  type WhereLabels,
} from './find-session';
import { sampleDeck, slideOf, textBox, titleBox, deckOf } from '../test-support/deck-fixtures';
import { paragraphText } from './slide-text';

const S = (over: Partial<SlideFindSettings> = {}): SlideFindSettings => ({ ...DEFAULT_SLIDE_FIND_SETTINGS, ...over });
const ctx = (over: Partial<FindContext> = {}): FindContext => ({ activeSlideIndex: 0, selectionIds: [], ...over });
const labels: WhereLabels = {
  slide: (n) => `Slide ${n}`, cell: (r, c) => `R${r}C${c}`, notes: 'Notes', slideTitle: 'Slide title',
  textBox: 'Text', shape: 'Shape', table: 'Table', chartTitle: 'Chart title', chartCategory: 'Category', chartSeries: 'Series',
};

describe('toFindOptions / searchDeck', () => {
  it('maps the scope and never searches notes for a selection scope', () => {
    const o = toFindOptions(S({ scope: 'selection' }), ctx({ selectionIds: ['t1'] }));
    expect(o.scope).toBe('selection');
    expect(o.selectedElementIds).toEqual(['t1']);
    expect(o.includeNotes).toBe(false);
    expect(toFindOptions(S(), ctx()).includeNotes).toBe(true);
    expect(toFindOptions(S({ includeNotes: false }), ctx()).includeNotes).toBe(false);
  });

  it('finds across text boxes, shapes, table cells and notes, in slide order', () => {
    const deck = sampleDeck();
    const res = searchDeck(deck, '시장', S(), ctx());
    expect(res.matches.map((m) => `${m.slideIndex}:${m.target.kind}`)).toEqual([
      '1:paragraph', // title element
      '1:paragraph', // 시장 규모는
      '1:paragraph', // 해외 시장은
    ]);
    const notes = searchDeck(deck, '노트', S(), ctx());
    expect(notes.matches.map((m) => m.target.kind)).toEqual(['notes']);
    expect(searchDeck(deck, '노트', S({ includeNotes: false }), ctx()).matches).toHaveLength(0);
    expect(searchDeck(deck, '120', S(), ctx()).matches[0].target.kind).toBe('cell');
  });

  it('scope "slide" uses the active slide, scope "selection" only the selected elements', () => {
    const deck = sampleDeck();
    expect(searchDeck(deck, '시장', S({ scope: 'slide' }), ctx({ activeSlideIndex: 0 })).matches).toHaveLength(0);
    expect(searchDeck(deck, '시장', S({ scope: 'slide' }), ctx({ activeSlideIndex: 1 })).matches.length).toBeGreaterThan(0);
    const sel = searchDeck(deck, '시장', S({ scope: 'selection' }), ctx({ activeSlideIndex: 1, selectionIds: ['b2'] }));
    expect(sel.matches.every((m) => m.elementId === 'b2')).toBe(true);
    expect(sel.matches).toHaveLength(2);
    expect(searchDeck(deck, '시장', S({ scope: 'selection' }), ctx({ activeSlideIndex: 1 })).matches).toHaveLength(0);
  });

  it('empty and hostile queries never throw', () => {
    const deck = sampleDeck();
    for (const q of ['', '(', '[', '\\', '.*', '$&', 'a'.repeat(10_000)]) {
      expect(() => searchDeck(deck, q, S(), ctx())).not.toThrow();
    }
    expect(searchDeck(deck, '', S(), ctx())).toEqual({ matches: [], truncated: false });
    expect(planReplaceEverything(deck, 'a'.repeat(50_000), S(), ctx(), 'x').count).toBe(0);
  });

  it('long queries are clamped instead of overflowing the regular expression engine', () => {
    const long = `시장${'x'.repeat(5000)}`;
    expect(clampFindQuery(long)).toHaveLength(MAX_FIND_QUERY_CHARS);
    expect(searchDeck(sampleDeck(), long, S(), ctx()).matches).toHaveLength(0);
    expect(clampFindQuery('short')).toBe('short');
  });
});

describe('navigation, counter and wrap-around', () => {
  const deck = deckOf([
    slideOf('a', 'A', [titleBox('ta', 'cat dog cat')]),
    slideOf('b', 'B', [titleBox('tb', 'bird'), textBox('xb', ['cat'])]),
    slideOf('c', 'C', [titleBox('tc', 'fish cat')]),
  ]);
  const { matches } = searchDeck(deck, 'cat', S(), ctx());

  it('cycles forward with wrap-around and counts n / m', () => {
    expect(matches).toHaveLength(4);
    let active = positionBeforeSlide(0);
    const visited: number[] = [];
    for (let i = 0; i < 6; i += 1) {
      const m = pickMatch(matches, active, 1, false)!;
      active = matchPosition(m);
      visited.push(counterFor({ matches, truncated: false }, active).current);
    }
    expect(visited).toEqual([1, 2, 3, 4, 1, 2]);
  });

  it('cycles backward with wrap-around', () => {
    let active = positionBeforeSlide(0);
    const visited: number[] = [];
    for (let i = 0; i < 5; i += 1) {
      const m = pickMatch(matches, active, -1, false)!;
      active = matchPosition(m);
      visited.push(counterFor({ matches, truncated: false }, active).current);
    }
    expect(visited).toEqual([4, 3, 2, 1, 4]);
  });

  it('inclusive pick accepts a match at the active position (typing a new query)', () => {
    const first = matchPosition(matches[0]);
    expect(pickMatch(matches, first, 1, true)).toBe(matches[0]);
    expect(pickMatch(matches, first, 1, false)).toBe(matches[1]);
  });

  it('counter reports 0 when the active position is not on a match and flags truncation', () => {
    expect(counterFor({ matches, truncated: false }, null)).toEqual({ current: 0, total: 4, more: false });
    expect(counterFor({ matches, truncated: true }, positionBeforeSlide(1))).toEqual({ current: 0, total: 4, more: true });
    expect(counterFor({ matches: [], truncated: false }, null)).toEqual({ current: 0, total: 0, more: false });
    expect(pickMatch([], null, 1, false)).toBeNull();
  });

  it('effectiveActive restarts at the slide on screen when the user navigated away', () => {
    const remembered = matchPosition(matches[3]); // slide 2
    expect(effectiveActive(remembered, 2)).toBe(remembered);
    expect(effectiveActive(remembered, 0)).toEqual(positionBeforeSlide(0));
    expect(effectiveActive(null, 1)).toEqual(positionBeforeSlide(1));
  });

  it('positionAfterReplace continues behind the inserted text (no re-replacing inside the replacement)', () => {
    const m = matches[0];
    const after = positionAfterReplace(m, 7);
    expect(after.start).toBe(m.start + 6);
    expect(positionAfterReplace(m, 0).start).toBe(m.start);
  });
});

describe('replace (current and all) as pure plans', () => {
  const deck = deckOf([
    slideOf('a', 'A', [titleBox('ta', 'Cat and cat'), textBox('xa', ['cat'])], 'cat notes'),
    slideOf('b', 'B', [textBox('xb', ['concat'])]),
  ]);

  it('replaces only the active match; the input deck is untouched', () => {
    const { matches } = searchDeck(deck, 'cat', S(), ctx());
    const active = matchPosition(matches[1]);
    const res = planReplaceCurrent(deck, matches, active, 'dog')!;
    expect(res.plan.count).toBe(1);
    const after = searchDeck(res.plan.deck, 'cat', S(), ctx());
    expect(after.matches).toHaveLength(matches.length - 1);
    expect(paragraphText((deck.slides[0].elements[0] as never as { paragraphs: Array<{ runs: Array<{ text: string }> }> }).paragraphs[0] as never)).toBe('Cat and cat');
  });

  it('returns null when the active position is not on a match', () => {
    const { matches } = searchDeck(deck, 'cat', S(), ctx());
    expect(planReplaceCurrent(deck, matches, positionBeforeSlide(0), 'x')).toBeNull();
    expect(planReplaceCurrent(deck, matches, null, 'x')).toBeNull();
  });

  it('replace all covers every field kind in scope, with whole-word and case options, as ONE plan', () => {
    const all = planReplaceEverything(deck, 'cat', S(), ctx(), 'dog');
    expect(all.count).toBe(5); // title x2, text box, notes, "concat"
    expect(all.changedSlideIds.sort()).toEqual(['a', 'b']);
    expect(searchDeck(all.deck, 'cat', S(), ctx()).matches).toHaveLength(0);
    const word = planReplaceEverything(deck, 'cat', S({ wholeWord: true, matchCase: true }), ctx(), 'dog');
    expect(word.count).toBe(3); // "Cat" (case) and "concat" excluded
    const scoped = planReplaceEverything(deck, 'cat', S({ scope: 'slide' }), ctx({ activeSlideIndex: 1 }), 'dog');
    expect(scoped.count).toBe(1);
  });

  it('nothing to replace keeps the same deck reference (no history step)', () => {
    const none = planReplaceEverything(deck, 'zzz', S(), ctx(), 'x');
    expect(none.count).toBe(0);
    expect(none.deck).toBe(deck);
  });

  it('a replacement that contains the query does not loop', () => {
    const res = planReplaceEverything(deck, 'cat', S(), ctx(), 'catcat');
    expect(res.count).toBe(5);
    expect(searchDeck(res.deck, 'cat', S(), ctx()).matches.length).toBe(10);
  });

  it('applyEditsToString is re-exported and consistent with the plans', () => {
    expect(applyEditsToString('abc', [{ start: 1, end: 2, text: 'X' }])).toBe('aXc');
    expect(findInDeck(deck, 'cat').matches.length).toBe(5);
  });
});

describe('locations and selection helpers', () => {
  const deck = sampleDeck();

  it('describes where a match is (cell reference for tables, notes, chart parts)', () => {
    const cell = searchDeck(deck, '155', S(), ctx()).matches[0];
    expect(describeMatchWhere(deck, cell, labels)).toBe('Slide 2 · Table R3C2');
    const note = searchDeck(deck, '둘째 줄', S(), ctx()).matches[0];
    expect(describeMatchWhere(deck, note, labels)).toBe('Slide 2 · Notes');
    const shape = searchDeck(deck, '핵심 성과', S(), ctx()).matches[0];
    expect(describeMatchWhere(deck, shape, labels)).toBe('Slide 3 · Shape');
    const chartTitle = searchDeck(deck, '분기 실적', S(), ctx()).matches[0];
    expect(describeMatchWhere(deck, chartTitle, labels)).toBe('Slide 3 · Chart title');
    const text = searchDeck(deck, '사업 계획', S(), ctx()).matches[0];
    expect(describeMatchWhere(deck, text, labels)).toBe('Slide 1 · Text');
  });

  it('selects the element of a match but not notes / slide labels', () => {
    const m = searchDeck(deck, '시장 규모', S(), ctx()).matches[0];
    expect(elementIdToSelect(m)).toBe('b2');
    const note = searchDeck(deck, '둘째 줄', S(), ctx()).matches[0];
    expect(elementIdToSelect(note)).toBeNull();
  });

  it('collects the hit elements of one slide', () => {
    const { matches } = searchDeck(deck, '시장', S(), ctx());
    expect([...hitElementIds(matches, 1)].sort()).toEqual(['b2', 't2']);
    expect(hitElementIds(matches, 0).size).toBe(0);
  });
});
