import { describe, expect, it } from 'vitest';
import { cloneDeck } from './slide-model';
import {
  createFindRegExp, findInDeck, nextMatch, nextMatchIndex, planReplace, planReplaceAll, spliceRuns,
} from './slide-find';
import { paragraphText } from './slide-text';
import { bodyBox, chartEl, deckOf, para, run, sampleDeck, shapeEl, slideOf, tableEl, textBox, titleBox } from '../test-support/deck-fixtures';

function texts(deck: ReturnType<typeof sampleDeck>, slideIdx: number, elId: string): string[] {
  const el = deck.slides[slideIdx].elements.find((e) => e.id === elId)!;
  return el.kind === 'text' || el.kind === 'shape' ? el.paragraphs.map(paragraphText) : [];
}

describe('findInDeck', () => {
  it('finds in titles, text boxes, shape text, table cells, chart text and notes in document order', () => {
    const deck = sampleDeck();
    deck.slides[0].notes = '분기 시작 노트';
    const { matches, truncated } = findInDeck(deck, '분기');
    expect(truncated).toBe(false);
    const where = matches.map((m) => `${m.slideIndex}:${m.elementId}:${m.target.kind}`);
    expect(where).toEqual([
      '0:notes:notes',
      '1:tbl2:cell', '1:tbl2:cell', '1:tbl2:cell',
      '2:cht3:chartTitle', '2:cht3:chartCategory', '2:cht3:chartCategory',
    ]);
    const orders = matches.map((m) => [m.slideIndex, m.fieldIndex, m.start]);
    const sorted = [...orders].sort((a, b) => a[0] - b[0] || a[1] - b[1] || a[2] - b[2]);
    expect(orders).toEqual(sorted);
    expect(matches.filter((m) => m.target.kind === 'cell').map((m) => m.cellRef)).toEqual([
      { row: 0, col: 0 }, { row: 1, col: 0 }, { row: 2, col: 0 },
    ]);
    expect(matches.some((m) => m.target.kind === 'chartCategory')).toBe(true);
    expect(matches.some((m) => m.target.kind === 'chartTitle')).toBe(true);
  });

  it('does not count a Slide.title label that merely mirrors the visible title, but does count an independent one', () => {
    const deck = sampleDeck();
    const mirrored = findInDeck(deck, '시장 현황');
    expect(mirrored.matches.map((m) => m.target.kind)).toEqual(['paragraph']);
    const labelOnly = findInDeck(deck, '표지');
    expect(labelOnly.matches.map((m) => m.target.kind)).toEqual(['slideTitle']);
    expect(labelOnly.matches[0].elementId).toBe('title');
  });

  it('honours case and whole-word options (Unicode aware, Korean)', () => {
    const deck = deckOf([slideOf('a', 'x', [bodyBox('b', ['Cat catalog CAT', '회사 회사는 우리회사'])])]);
    expect(findInDeck(deck, 'cat').matches).toHaveLength(3);
    expect(findInDeck(deck, 'cat', { matchCase: true }).matches).toHaveLength(1); // only inside "catalog"
    expect(findInDeck(deck, 'Cat', { matchCase: true }).matches).toHaveLength(1);
    expect(findInDeck(deck, 'cat', { wholeWord: true }).matches.map((m) => m.text)).toEqual(['Cat', 'CAT']);
    expect(findInDeck(deck, '회사', { wholeWord: true }).matches).toHaveLength(1);
    expect(findInDeck(deck, '회사').matches).toHaveLength(3);
  });

  it('treats the query literally (regexp metacharacters) and ignores an empty query', () => {
    const deck = deckOf([slideOf('a', 'x', [bodyBox('b', ['a.c (x) [y] a+b $1 \\d', 'abc'])])]);
    expect(findInDeck(deck, '.').matches).toHaveLength(1);
    expect(findInDeck(deck, '(x)').matches).toHaveLength(1);
    expect(findInDeck(deck, '[y]').matches).toHaveLength(1);
    expect(findInDeck(deck, 'a+b').matches).toHaveLength(1);
    expect(findInDeck(deck, '$1').matches).toHaveLength(1);
    expect(findInDeck(deck, '\\d').matches).toHaveLength(1);
    expect(findInDeck(deck, '').matches).toEqual([]);
    expect(createFindRegExp('', {})).toBeNull();
  });

  it('matches decomposed (NFD) Hangul for a composed query and vice versa', () => {
    const nfd = '한글 문서'.normalize('NFD');
    const deck = deckOf([slideOf('a', 'x', [bodyBox('b', [nfd])])]);
    const hit = findInDeck(deck, '한글').matches;
    expect(hit).toHaveLength(1);
    expect(hit[0].text).toBe('한글'.normalize('NFD'));
    expect(findInDeck(deckOf([slideOf('a', 'x', [bodyBox('b', ['한글'])])]), nfd.slice(0, 6)).matches.length).toBeGreaterThan(0);
  });

  it('finds across run boundaries inside one paragraph', () => {
    const p = para([run('안녕'), run('하세요', { bold: true })]);
    const deck = deckOf([slideOf('a', 'x', [textBox('t', [p])])]);
    const m = findInDeck(deck, '녕하').matches;
    expect(m).toHaveLength(1);
    expect([m[0].start, m[0].end]).toEqual([1, 3]);
  });

  it('scopes: slide, selection, and out-of-range slide index', () => {
    const deck = sampleDeck();
    const all = findInDeck(deck, '분기').matches.length;
    const s1 = findInDeck(deck, '분기', { scope: 'slide', slideIndex: 1 }).matches;
    expect(s1.length).toBeGreaterThan(0);
    expect(s1.every((m) => m.slideIndex === 1)).toBe(true);
    expect(s1.length).toBeLessThan(all);
    const sel = findInDeck(deck, '분기', { scope: 'selection', slideIndex: 1, selectedElementIds: ['tbl2'] }).matches;
    expect(sel.every((m) => m.elementId === 'tbl2')).toBe(true);
    expect(findInDeck(deck, '분기', { scope: 'selection', slideIndex: 1, selectedElementIds: [] }).matches).toEqual([]);
    expect(findInDeck(deck, '분기', { scope: 'slide', slideIndex: 99 }).matches).toEqual([]);
    deck.activeSlideIndex = 1;
    expect(findInDeck(deck, '분기', { scope: 'slide' }).matches.every((m) => m.slideIndex === 1)).toBe(true);
  });

  it('caps results and reports truncation; excluding notes works', () => {
    const lines = Array.from({ length: 50 }, () => 'aaaa');
    const deck = deckOf([slideOf('a', 'x', [bodyBox('b', lines)], 'aaaa')]);
    const capped = findInDeck(deck, 'a', { maxMatches: 10 });
    expect(capped.matches).toHaveLength(10);
    expect(capped.truncated).toBe(true);
    expect(findInDeck(deck, 'aaaa', { includeNotes: false }).matches).toHaveLength(50);
    expect(findInDeck(deck, 'aaaa').matches).toHaveLength(51);
  });

  it('survives hostile content: huge fields, odd characters, empty deck', () => {
    const big = 'ab'.repeat(200_000);
    const deck = deckOf([slideOf('a', 'x', [bodyBox('b', [big, '\u0000\ud800 mixed 😀 text'])], '😀'.repeat(1000))]);
    expect(findInDeck(deck, 'ba', { maxMatches: 5 }).matches).toHaveLength(5);
    expect(findInDeck(deck, '😀').matches).toHaveLength(1001);
    expect(findInDeck(deckOf([]), 'x').matches).toEqual([]);
  });
});

describe('nextMatchIndex / nextMatch', () => {
  const deck = sampleDeck();
  const { matches } = findInDeck(deck, '분기');

  it('wraps in both directions and handles empty lists', () => {
    expect(nextMatchIndex([], null)).toBe(-1);
    expect(nextMatchIndex(matches, null, 1)).toBe(0);
    expect(nextMatchIndex(matches, null, -1)).toBe(matches.length - 1);
    expect(nextMatchIndex(matches, matches[matches.length - 1], 1)).toBe(0);
    expect(nextMatchIndex(matches, matches[0], -1)).toBe(matches.length - 1);
    expect(nextMatch(matches, matches[0], 1)).toBe(matches[1]);
    expect(nextMatch([], null)).toBeNull();
  });

  it('is positional: inclusive accepts the active match itself, and stale actives still work', () => {
    expect(nextMatchIndex(matches, matches[2], 1, true)).toBe(2);
    expect(nextMatchIndex(matches, matches[2], 1, false)).toBe(3);
    const stale = { slideIndex: matches[2].slideIndex, fieldIndex: matches[2].fieldIndex, start: matches[2].start + 0.5 };
    expect(nextMatchIndex(matches, stale, 1)).toBe(3);
    expect(nextMatchIndex(matches, stale, -1)).toBe(2);
  });
});

describe('spliceRuns', () => {
  it('replaces inside a single run keeping its format', () => {
    const out = spliceRuns([run('Hello world', { bold: true })], 6, 11, '세계');
    expect(out).toHaveLength(1);
    expect(out[0]).toMatchObject({ text: 'Hello 세계', bold: true });
  });

  it('spans runs: replacement takes the first run format, overlapped text is removed, emptied runs dropped', () => {
    const runs = [run('abc', { bold: true }), run('def', { italic: true }), run('ghi', { color: '#FF0000' })];
    const out = spliceRuns(runs, 1, 8, 'X');
    expect(out.map((r) => r.text)).toEqual(['aX', 'i']);
    expect(out[0].bold).toBe(true);
    expect(out[1].color).toBe('#FF0000');
    const whole = spliceRuns(runs, 0, 9, '');
    expect(whole).toHaveLength(1);
    expect(whole[0].text).toBe('');
  });

  it('a match that starts exactly at a run boundary belongs to the following run', () => {
    const runs = [run('ab', { bold: true }), run('cd')];
    const out = spliceRuns(runs, 2, 4, 'ZZ');
    expect(out.map((r) => [r.text, !!r.bold])).toEqual([['ab', true], ['ZZ', false]]);
  });

  it('out-of-range offsets are a no-op copy', () => {
    const runs = [run('abc')];
    const out = spliceRuns(runs, 10, 12, 'X');
    expect(out).toEqual(runs);
    expect(out[0]).not.toBe(runs[0]);
  });
});

describe('planReplace / planReplaceAll', () => {
  it('replaces all across slides immutably, shares untouched slides, counts occurrences', () => {
    const deck = sampleDeck();
    const snapshot = JSON.stringify(deck);
    const plan = planReplaceAll(deck, '분기', {}, '쿼터');
    expect(JSON.stringify(deck)).toBe(snapshot); // input untouched
    expect(plan.count).toBeGreaterThan(3);
    expect(plan.deck).not.toBe(deck);
    expect(plan.deck.slides[0].id).toBe('s1');
    expect(findInDeck(plan.deck, '분기').matches).toEqual([]);
    expect(findInDeck(plan.deck, '쿼터').matches).toHaveLength(plan.count);
    const t = plan.deck.slides[1].elements.find((e) => e.id === 'tbl2');
    expect(t?.kind === 'table' && t.rows.map((r) => r.cells[0].text)).toEqual(['쿼터', '1쿼터', '2쿼터']);
    expect(plan.deck.slides[2]).not.toBe(deck.slides[2]); // chart changed
    expect(plan.deck.slides[1].elements.find((e) => e.id === 't2')).toBe(deck.slides[1].elements.find((e) => e.id === 't2'));
    expect(plan.changedSlideIds.sort()).toEqual(['s1', 's2', 's3'].filter((id) => plan.changedSlideIds.includes(id)).sort());
  });

  it('returns the very same deck when there is nothing to replace', () => {
    const deck = sampleDeck();
    const plan = planReplaceAll(deck, '없는말', {}, 'x');
    expect(plan.deck).toBe(deck);
    expect(plan.count).toBe(0);
    expect(planReplace(deck, [], 'x').deck).toBe(deck);
  });

  it('replace one: only the chosen match changes; undo is the caller keeping the old deck', () => {
    const deck = deckOf([slideOf('a', 'x', [bodyBox('b', ['foo foo', 'foo'])])]);
    const matches = findInDeck(deck, 'foo').matches;
    const plan = planReplace(deck, [matches[1]], 'bar');
    expect(texts(plan.deck, 0, 'b')).toEqual(['foo bar', 'foo']);
    expect(texts(deck, 0, 'b')).toEqual(['foo foo', 'foo']);
  });

  it('replace across runs keeps surrounding formatting and the first run format for the replacement', () => {
    const p = para([run('안녕', { bold: true }), run('하세요 여러분', { italic: true })]);
    const deck = deckOf([slideOf('a', 'x', [textBox('t', [p])])]);
    const plan = planReplaceAll(deck, '녕하', {}, '-');
    const el = plan.deck.slides[0].elements[0];
    expect(el.kind === 'text' && el.paragraphs[0].runs.map((r) => [r.text, !!r.bold, !!r.italic])).toEqual([['안-', true, false], ['세요 여러분', false, true]]);
  });

  it('replacement text is literal ($& and friends) and line breaks are flattened except in notes', () => {
    const deck = deckOf([slideOf('a', 'x', [bodyBox('b', ['price'])], 'price')]);
    const plan = planReplaceAll(deck, 'price', {}, '$& $1\nline2');
    expect(texts(plan.deck, 0, 'b')).toEqual(['$& $1 line2']);
    expect(plan.deck.slides[0].notes).toBe('$& $1\nline2');
  });

  it('empty replacement deletes text; a fully matched paragraph keeps one empty run', () => {
    const deck = deckOf([slideOf('a', 'x', [bodyBox('b', ['삭제', '유지 삭제'])])]);
    const plan = planReplaceAll(deck, '삭제', {}, '');
    const el = plan.deck.slides[0].elements[0];
    expect(el.kind === 'text' && el.paragraphs[0].runs).toHaveLength(1);
    expect(texts(plan.deck, 0, 'b')).toEqual(['', '유지 ']);
  });

  it('skips stale matches instead of corrupting text', () => {
    const deck = deckOf([slideOf('a', 'x', [bodyBox('b', ['hello world'])])]);
    const matches = findInDeck(deck, 'world').matches;
    const edited = cloneDeck(deck);
    const el = edited.slides[0].elements[0];
    if (el.kind === 'text') el.paragraphs[0].runs[0].text = 'hello there world!!';
    const plan = planReplace(edited, matches, 'X');
    expect(plan.count).toBe(0);
    expect(plan.skipped).toBe(1);
    expect(plan.deck).toBe(edited);
    expect(planReplace(edited, [{ ...matches[0], slideId: 'gone' }], 'X').skipped).toBe(1);
  });

  it('keeps Slide.title in sync when the mirrored visible title is replaced, and edits independent labels directly', () => {
    const deck = sampleDeck();
    const plan = planReplaceAll(deck, '시장', {}, '글로벌 시장');
    expect(plan.deck.slides[1].title).toBe('글로벌 시장 현황');
    const label = planReplaceAll(deck, '표지', {}, '커버');
    expect(label.deck.slides[0].title).toBe('커버');
    expect(label.count).toBe(1);
  });

  it('replaces chart text, table cells and shape text; respects the selection scope', () => {
    const deck = deckOf([slideOf('a', 'x', [shapeEl('sh', 'AAA'), tableEl('tb', [['AAA', 'b'], ['c', 'AAA']]), chartEl('ch'), titleBox('t', 'AAA')])]);
    const sel = planReplaceAll(deck, 'AAA', { scope: 'selection', slideIndex: 0, selectedElementIds: ['tb'] }, 'Z');
    expect(sel.count).toBe(2);
    expect(texts(sel.deck, 0, 'sh')).toEqual(['AAA']);
    const all = planReplaceAll(deck, 'AAA', {}, 'Z');
    expect(all.count).toBeGreaterThanOrEqual(4);
    const chart = planReplaceAll(deck, '목표', {}, 'Target');
    const el = chart.deck.slides[0].elements.find((e) => e.id === 'ch');
    expect(el?.kind === 'chart' && el.series[0].name).toBe('Target');
    expect(el?.kind === 'chart' && el.series[0].values).toEqual([10, 20.5]);
  });

  it('reports truncation for replace-all beyond the hard cap guard (small caps via maxMatches are overridden)', () => {
    const deck = deckOf([slideOf('a', 'x', [bodyBox('b', Array.from({ length: 30 }, () => 'z z z'))])]);
    const plan = planReplaceAll(deck, 'z', { maxMatches: 2 }, 'y');
    expect(plan.count).toBe(90);
    expect(plan.truncated).toBe(false);
  });
});
