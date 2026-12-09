import { describe, expect, it } from 'vitest';
import { recalculateWorkbook } from './calc-engine';
import {
  createTextMatcher,
  findMatches,
  nextMatchIndex,
  replaceAll,
  replaceInText,
  replaceOne,
  type CellEdit,
  type CellPosition,
  type FindMatch,
} from './find-replace';
import { parseUserInput } from './number-format';
import { createSampleWorkbook } from './sample-workbooks';
import { cellKey, cloneWorkbook, getCell, WorkbookHistory, type Workbook } from './workbook-model';
import { sheetFromRows, workbookOf } from '../test-support/grid-fixtures';

/** Minimal stand-in for the host's edit path (same rules as typing into a cell). */
function applyEdits(wb: Workbook, edits: CellEdit[]): void {
  for (const e of edits) {
    const sheet = wb.sheets[e.sheet];
    const key = cellKey(e.row, e.col);
    const prev = sheet.cells[key];
    if (e.after === '') {
      if (prev?.style || prev?.note) sheet.cells[key] = { ...prev, raw: '', value: null };
      else delete sheet.cells[key];
    } else if (e.after.startsWith('=')) {
      sheet.cells[key] = { ...prev, raw: e.after, value: null };
    } else {
      const parsed = parseUserInput(e.after);
      sheet.cells[key] = { ...prev, raw: e.after, value: parsed.value };
    }
  }
  recalculateWorkbook(wb);
}

const pos = (sheet: number, row: number, col: number): CellPosition => ({ sheet, row, col });
const keys = (ms: FindMatch[]) => ms.map((m) => `${m.sheet}:${m.row}:${m.col}`);

describe('createTextMatcher / replaceInText', () => {
  it('treats the query literally (regexp metacharacters and $ patterns are escaped)', () => {
    expect(replaceInText('a.b (1+1)* [x] $5', '(1+1)*', '$&$1')).toEqual({ text: 'a.b $&$1 [x] $5', count: 1 });
    expect(replaceInText('axb a.b', 'a.b', '-')).toEqual({ text: 'axb -', count: 1 });
    expect(createTextMatcher('')).toBeNull();
  });

  it('is case-insensitive for Latin, Greek, Cyrillic and Korean text, but honours matchCase', () => {
    for (const [text, query] of [['Straße ÄÖ', 'äö'], ['ΑΛΦΑ', 'αλφα'], ['Привет', 'ПРИВЕТ'], ['알파 프로', '알파']]) {
      expect(createTextMatcher(query)?.test(text)).toBe(true);
    }
    expect(createTextMatcher('äö', { matchCase: true })?.test('ÄÖ')).toBe(false);
    expect(createTextMatcher('ÄÖ', { matchCase: true })?.test('ÄÖ')).toBe(true);
  });

  it('matches decomposed Hangul (NFD) with a composed query and replaces on the composed form', () => {
    const nfd = '알파'.normalize('NFD');
    expect(nfd).not.toBe('알파');
    expect(createTextMatcher('알파')?.test(nfd)).toBe(true);
    expect(replaceInText(nfd, '알파', '베타')).toEqual({ text: '베타', count: 1 });
  });

  it('whole-cell matching needs the entire text to equal the query', () => {
    expect(createTextMatcher('abc', { wholeCell: true })?.test('abc')).toBe(true);
    expect(createTextMatcher('abc', { wholeCell: true })?.test('xabc')).toBe(false);
    expect(createTextMatcher('ABC', { wholeCell: true })?.test('abc')).toBe(true);
    expect(createTextMatcher('ABC', { wholeCell: true, matchCase: true })?.test('abc')).toBe(false);
  });

  it('counts every occurrence, supports empty replacement and very long text', () => {
    expect(replaceInText('aaa', 'a', 'b')).toEqual({ text: 'bbb', count: 3 });
    expect(replaceInText('a-b-c', '-', '')).toEqual({ text: 'abc', count: 2 });
    const long = `${'가나다라 '.repeat(50_000)}끝`;
    const out = replaceInText(long, '끝', 'END');
    expect(out.count).toBe(1);
    expect(out.text.endsWith('END')).toBe(true);
  });
});

describe('findMatches', () => {
  const wb = createSampleWorkbook('sales', 'ko');

  it('returns matches in sheet order then row-major, one per cell, with kind and matchedIn', () => {
    const { matches, truncated } = findMatches(wb, 'all', '매출');
    expect(truncated).toBe(false);
    // Sheet 2 also matches through the formula text (='매출 요약'!F7).
    expect(keys(matches)).toEqual(['0:0:0', '1:1:0', '1:1:1', '1:2:0', '1:2:1']);
    expect(matches[0]).toMatchObject({ kind: 'value', matchedIn: 'raw', text: '분기별 제품 매출 현황' });
    // Row-major inside a sheet: rows ascending, columns ascending.
    const rows = keys(findMatches(wb, 0, '₩').matches).map((k) => k.split(':').map(Number));
    expect(rows.every((r, i) => i === 0 || r[1] > rows[i - 1][1] || (r[1] === rows[i - 1][1] && r[2] > rows[i - 1][2]))).toBe(true);
  });

  it('separates formula text from displayed values', () => {
    const formulas = findMatches(wb, 0, 'SUM(B3', { inValues: false }).matches;
    expect(keys(formulas)).toEqual(['0:2:5', '0:6:1']);
    expect(formulas[0]).toMatchObject({ kind: 'formula', matchedIn: 'raw', text: '=SUM(B3:E3)' });
    expect(findMatches(wb, 0, 'SUM(B3', { inFormulas: false }).matches).toEqual([]);
    // "₩" only exists in the displayed text of numeric cells (the raw value is a plain number).
    expect(findMatches(wb, 0, '₩', { inValues: false }).matches).toEqual([]);
    const shown = findMatches(wb, 0, '₩').matches;
    expect(shown.length).toBeGreaterThan(10);
    expect(shown.every((m) => m.matchedIn === 'display' && m.kind === 'value')).toBe(true);
  });

  it('honours scope: one sheet, all sheets, selection', () => {
    expect(keys(findMatches(wb, 1, '연간').matches)).toEqual(['1:1:0']);
    expect(keys(findMatches(wb, 0, '연간').matches)).toEqual(['0:1:5']);
    expect(keys(findMatches(wb, 'all', '연간').matches)).toEqual(['0:1:5', '1:1:0']);
    const inSel = findMatches(wb, 0, '프로', { within: 'selection', selection: { startRow: 3, startCol: 0, endRow: 5, endCol: 2 } });
    expect(inSel.matches).toEqual([]);
    const inSel2 = findMatches(wb, 0, '팩', { within: 'selection', selection: { startRow: 3, startCol: 0, endRow: 5, endCol: 2 } });
    expect(keys(inSel2.matches)).toEqual(['0:3:0']);
    expect(findMatches(wb, 9, '팩').matches).toEqual([]);
  });

  it('returns nothing for an empty query and reports truncation at the cap', () => {
    expect(findMatches(wb, 'all', '')).toEqual({ matches: [], truncated: false });
    const big = workbookOf(sheetFromRows(Array.from({ length: 30 }, (_, i) => [`item ${i}`, `item ${i}b`])));
    const capped = findMatches(big, 0, 'item', { maxMatches: 25 });
    expect(capped.matches).toHaveLength(25);
    expect(capped.truncated).toBe(true);
    expect(findMatches(big, 0, 'item', { maxMatches: 60 }).truncated).toBe(false);
  });

  it('finds error results by their displayed text but flags them as display matches', () => {
    const e = workbookOf(sheetFromRows([['=1/0', 'ok']]));
    const { matches } = findMatches(e, 0, '#DIV');
    expect(matches).toHaveLength(1);
    expect(matches[0]).toMatchObject({ kind: 'value', matchedIn: 'display', text: '#DIV/0!' });
  });

  it('finds Korean text regardless of case flags and matches whole cells only when asked', () => {
    expect(findMatches(wb, 0, '총계', { wholeCell: true }).matches).toHaveLength(1);
    expect(findMatches(wb, 0, '총', { wholeCell: true }).matches).toHaveLength(0);
    expect(findMatches(wb, 0, '총').matches).toHaveLength(1);
  });
});

describe('nextMatchIndex', () => {
  const matches = [pos(0, 1, 1), pos(0, 3, 0), pos(1, 0, 2), pos(1, 5, 5)];

  it.each([
    ['no active -> first', null, 1, 0],
    ['no active, backwards -> last', null, -1, 3],
    ['before all -> first', pos(0, 0, 0), 1, 0],
    ['on a match steps to the next one', pos(0, 1, 1), 1, 1],
    ['between matches picks the following one', pos(0, 2, 9), 1, 1],
    ['crosses sheets', pos(0, 3, 0), 1, 2],
    ['after the last wraps to the first', pos(1, 5, 5), 1, 0],
    ['backwards from the first wraps to the last', pos(0, 1, 1), -1, 3],
    ['backwards from a match picks the previous', pos(1, 0, 2), -1, 1],
    ['backwards between matches', pos(1, 0, 0), -1, 1],
  ] as Array<[string, CellPosition | null, 1 | -1, number]>)('%s', (_n, active, dir, expected) => {
    expect(nextMatchIndex(matches, active, dir)).toBe(expected);
  });

  it('inclusive mode keeps a match at the active cell (typing a new query)', () => {
    expect(nextMatchIndex(matches, pos(0, 3, 0), 1, true)).toBe(1);
    expect(nextMatchIndex(matches, pos(0, 3, 0), -1, true)).toBe(1);
    expect(nextMatchIndex([], pos(0, 0, 0), 1)).toBe(-1);
  });

  it('walks every one of 3+ matches and wraps (the legacy runFind ping-ponged between 1 and 2)', () => {
    const sheet = workbookOf(sheetFromRows([['hit'], ['x'], ['hit'], ['x'], ['hit']]));
    const found = findMatches(sheet, 0, 'hit').matches;
    expect(found).toHaveLength(3);

    // Verbatim algorithm of the old runFind: first match that is not the active cell.
    const legacy = (active: { row: number; col: number }) =>
      found.find((m) => !(m.row === active.row && m.col === active.col));
    let legacyActive = { row: -1, col: -1 };
    const legacyVisits: number[] = [];
    for (let i = 0; i < 6; i += 1) {
      const hit = legacy(legacyActive)!;
      legacyActive = { row: hit.row, col: hit.col };
      legacyVisits.push(hit.row);
    }
    expect(legacyVisits).toEqual([0, 2, 0, 2, 0, 2]); // never reaches row 4

    let active: CellPosition | null = null;
    const visits: number[] = [];
    for (let i = 0; i < 6; i += 1) {
      const m: FindMatch = found[nextMatchIndex(found, active, 1)];
      active = { sheet: m.sheet, row: m.row, col: m.col };
      visits.push(m.row);
    }
    expect(visits).toEqual([0, 2, 4, 0, 2, 4]);
  });
});

describe('replace plans', () => {
  it('does not mutate the workbook and reports before/after raw text', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    const snapshot = cloneWorkbook(wb);
    const plan = replaceAll(wb, 'all', '클라우드', '클라우드2');
    expect(wb).toEqual(snapshot);
    expect(plan.edits).toEqual([{ sheet: 0, row: 3, col: 0, before: '클라우드 팩', after: '클라우드2 팩' }]);
    expect(plan.count).toBe(1);
    expect(plan.skipped).toEqual([]);
  });

  it('rewrites formulas and constants in raw form and the host can recalculate them', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    const before = getCell(wb.sheets[0], 6, 1)?.value;
    const plan = replaceAll(wb, 0, 'B3:B6', 'B3:B5');
    expect(plan.edits).toEqual([
      { sheet: 0, row: 6, col: 1, before: '=SUM(B3:B6)', after: '=SUM(B3:B5)' },
      { sheet: 0, row: 7, col: 1, before: '=AVERAGE(B3:B6)', after: '=AVERAGE(B3:B5)' },
    ]);
    applyEdits(wb, plan.edits);
    const after = getCell(wb.sheets[0], 6, 1)?.value;
    expect(typeof before).toBe('number');
    expect((after as number) < (before as number)).toBe(true);
  });

  it('replaces number cells through the raw text when it matches, re-parsing sensibly', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    const plan = replaceAll(wb, 0, '1840000', '1900000', { wholeCell: true });
    expect(plan.edits).toEqual([{ sheet: 0, row: 2, col: 1, before: '1840000', after: '1900000' }]);
    applyEdits(wb, plan.edits);
    expect(getCell(wb.sheets[0], 2, 1)?.value).toBe(1900000);
    // The formula that depends on it recalculates in the same pass.
    expect(getCell(wb.sheets[0], 2, 5)?.value).toBe(1900000 + 2150000 + 2490000 + 2830000);
  });

  it('replaces inside the displayed text of a formatted number only when it re-parses to a number', () => {
    const wb = workbookOf(sheetFromRows([[{ raw: '1840000', style: { numFmt: '₩#,##0' } }]]));
    const ok = replaceAll(wb, 0, '1,8', '2,8', { inFormulas: false });
    expect(ok.edits).toEqual([{ sheet: 0, row: 0, col: 0, before: '1840000', after: '2840000' }]);
    const bad = replaceAll(wb, 0, '₩', 'KRW ', { inFormulas: false });
    expect(bad.edits).toEqual([]);
    expect(bad.skipped).toEqual([{ sheet: 0, row: 0, col: 0, reason: 'number-reparse' }]);
    const pct = workbookOf(sheetFromRows([[{ raw: '0.425', style: { numFmt: '0.0%' } }]]));
    expect(replaceAll(pct, 0, '42.5', '50.0', { inFormulas: false }).edits[0].after).toBe('0.5');
  });

  it('skips display-only matches: formula results, error values and no-op replacements', () => {
    const wb = workbookOf(sheetFromRows([['=1/0', '=1+2', 'x']]));
    const plan = replaceAll(wb, 0, '#DIV', 'Z');
    expect(plan.edits).toEqual([]);
    expect(plan.skipped).toEqual([{ sheet: 0, row: 0, col: 0, reason: 'formula-result' }]);
    const same = replaceAll(wb, 0, 'x', 'x');
    expect(same.edits).toEqual([]);
    expect(same.skipped).toEqual([{ sheet: 0, row: 0, col: 2, reason: 'no-change' }]);
    const errConst = workbookOf(sheetFromRows([['#N/A']]));
    errConst.sheets[0].cells['0:0'].value = { error: '#N/A' };
    expect(replaceAll(errConst, 0, 'N/A', 'x', { inFormulas: false }).skipped).toEqual([
      { sheet: 0, row: 0, col: 0, reason: 'error-value' },
    ]);
  });

  it('keeps the text prefix of apostrophe-escaped cells and replaces every occurrence in a cell', () => {
    const wb = workbookOf(sheetFromRows([["'123", 'aaa aaa']]));
    const plan = replaceAll(wb, 0, '123', '456', { wholeCell: true, inFormulas: false });
    expect(plan.edits).toEqual([{ sheet: 0, row: 0, col: 0, before: "'123", after: "'456" }]);
    const all = replaceAll(wb, 0, 'a', 'b');
    expect(all.edits).toEqual([{ sheet: 0, row: 0, col: 1, before: 'aaa aaa', after: 'bbb bbb' }]);
    expect(all.count).toBe(6);
  });

  it('allows an empty replacement (deleting text) and literal $ in the replacement', () => {
    const wb = workbookOf(sheetFromRows([['draft - final', 'price']]));
    expect(replaceAll(wb, 0, 'draft - ', '').edits[0].after).toBe('final');
    expect(replaceAll(wb, 0, 'price', '$&$$').edits[0].after).toBe('$&$$');
    expect(replaceAll(wb, 0, 'final', '', { wholeCell: true }).edits).toEqual([]);
    expect(replaceAll(wb, 0, 'draft - final', '', { wholeCell: true }).edits[0].after).toBe('');
  });

  it('replaceOne plans a single cell and ignores stale matches', () => {
    const wb = workbookOf(sheetFromRows([['cat', 'cat']]));
    const first = replaceOne(wb, pos(0, 0, 0), 'cat', 'dog');
    expect(first.edits).toEqual([{ sheet: 0, row: 0, col: 0, before: 'cat', after: 'dog' }]);
    expect(replaceOne(wb, pos(0, 0, 0), 'bird', 'dog').edits).toEqual([]);
    expect(replaceOne(wb, pos(0, 5, 5), 'cat', 'dog').edits).toEqual([]);
    expect(replaceOne(wb, pos(7, 0, 0), 'cat', 'dog').edits).toEqual([]);
  });

  it('one history snapshot restores everything after a replace-all across sheets', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    const original = cloneWorkbook(wb);
    const history = new WorkbookHistory();
    const plan = replaceAll(wb, 'all', '연간', '연도', { inValues: false });
    expect(plan.edits.length).toBe(2);
    history.push(wb); // the host pushes ONCE before mutating
    applyEdits(wb, plan.edits);
    expect(getCell(wb.sheets[0], 1, 5)?.raw).toBe('연도 합계');
    expect(getCell(wb.sheets[1], 1, 0)?.raw).toBe('연도 총매출');
    expect(getCell(wb.sheets[0], 1, 5)?.raw).not.toBe(getCell(original.sheets[0], 1, 5)?.raw);
    const restored = history.undo(wb);
    expect(restored).toEqual(original);
    expect(history.canUndo()).toBe(false);
  });

  it('respects the selection scope when replacing', () => {
    const wb = workbookOf(sheetFromRows([['a', 'a'], ['a', 'a']]));
    const plan = replaceAll(wb, 0, 'a', 'b', { within: 'selection', selection: { startRow: 1, startCol: 0, endRow: 1, endCol: 0 } });
    expect(plan.edits).toEqual([{ sheet: 0, row: 1, col: 0, before: 'a', after: 'b' }]);
  });
});
