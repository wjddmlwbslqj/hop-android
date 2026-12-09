import { describe, expect, it } from 'vitest';
import { sheetFromRows, workbookOf } from '../test-support/grid-fixtures';
import { applyReplacePlan } from './cell-edit';
import { recalculateWorkbook } from './calc-engine';
import {
  counterFor,
  DEFAULT_FIND_SETTINGS,
  hitKeysForSheet,
  indexOfActive,
  pickMatch,
  planReplaceAll,
  planReplaceCurrent,
  searchWorkbook,
  summarizePlan,
  toFindOptions,
  toPosition,
  type FindScope,
  type FindSettings,
} from './find-session';
import { getCell, WorkbookHistory } from './workbook-model';

const settings = (patch: Partial<FindSettings> = {}): FindSettings => ({ ...DEFAULT_FIND_SETTINGS, ...patch });
const scope = (sheetIndex = 0, selection: FindScope['selection'] = null): FindScope => ({ sheetIndex, selection });

function threeMatchBook() {
  return workbookOf(
    sheetFromRows([
      ['apple', 'pear', 'apple pie'],
      ['kiwi', 'APPLE', 5],
      ['=SUM(C2:C2)', 'plum', 'x'],
    ]),
  );
}

describe('find navigation', () => {
  it('walks every match and wraps around (no ping-pong between two cells)', () => {
    const wb = threeMatchBook();
    const { matches } = searchWorkbook(wb, 'apple', settings(), scope());
    expect(matches.map((m) => `${m.row}:${m.col}`)).toEqual(['0:0', '0:2', '1:1']);

    let active = toPosition(0, 0, 0);
    const visited: string[] = [];
    for (let i = 0; i < 7; i += 1) {
      const next = pickMatch(matches, active, 1, false);
      expect(next).not.toBeNull();
      active = toPosition(next!.sheet, next!.row, next!.col);
      visited.push(`${active.row}:${active.col}`);
    }
    expect(visited).toEqual(['0:2', '1:1', '0:0', '0:2', '1:1', '0:0', '0:2']);
  });

  it('walks backwards with wrap-around', () => {
    const wb = threeMatchBook();
    const { matches } = searchWorkbook(wb, 'apple', settings(), scope());
    let active = toPosition(0, 0, 0);
    const visited: string[] = [];
    for (let i = 0; i < 4; i += 1) {
      const prev = pickMatch(matches, active, -1, false)!;
      active = toPosition(prev.sheet, prev.row, prev.col);
      visited.push(`${active.row}:${active.col}`);
    }
    expect(visited).toEqual(['1:1', '0:2', '0:0', '1:1']);
  });

  it('typing a query is inclusive: the match under the cursor counts, an empty query finds nothing', () => {
    const wb = threeMatchBook();
    const { matches } = searchWorkbook(wb, 'apple', settings(), scope());
    expect(pickMatch(matches, toPosition(0, 0, 0), 1, true)).toMatchObject({ row: 0, col: 0 });
    expect(pickMatch(matches, toPosition(0, 0, 0), 1, false)).toMatchObject({ row: 0, col: 2 });
    expect(searchWorkbook(wb, '', settings(), scope()).matches).toEqual([]);
    expect(pickMatch([], toPosition(0, 0, 0), 1, false)).toBeNull();
  });

  it('counts n / m from the active cell and flags capped results', () => {
    const wb = threeMatchBook();
    const result = searchWorkbook(wb, 'apple', settings(), scope());
    expect(counterFor(result, toPosition(0, 0, 2))).toEqual({ current: 2, total: 3, more: false });
    expect(counterFor(result, toPosition(0, 2, 2))).toEqual({ current: 0, total: 3, more: false });
    expect(indexOfActive(result.matches, toPosition(0, 1, 1))).toBe(2);
    expect(counterFor({ matches: result.matches, truncated: true }, toPosition(0, 0, 0)).more).toBe(true);
  });
});

describe('find options', () => {
  it('honours match case and whole cell', () => {
    const wb = threeMatchBook();
    expect(searchWorkbook(wb, 'apple', settings({ matchCase: true }), scope()).matches).toHaveLength(2);
    expect(searchWorkbook(wb, 'apple', settings({ wholeCell: true }), scope()).matches).toHaveLength(2);
    expect(searchWorkbook(wb, 'apple', settings({ wholeCell: true, matchCase: true }), scope()).matches).toHaveLength(1);
  });

  it('searches formula text only when "formulas" is on', () => {
    const wb = threeMatchBook();
    expect(searchWorkbook(wb, 'SUM(', settings(), scope()).matches).toHaveLength(1);
    expect(searchWorkbook(wb, 'SUM(', settings({ inFormulas: false }), scope()).matches).toHaveLength(0);
  });

  it('restricts to the frozen selection and spans sheets on demand', () => {
    const first = sheetFromRows([['a', 'a'], ['a', 'b']], 'One');
    const second = sheetFromRows([['a']], 'Two');
    const wb = workbookOf(first, second);
    const sel = { startRow: 0, startCol: 0, endRow: 0, endCol: 0 };
    expect(searchWorkbook(wb, 'a', settings(), scope(0)).matches).toHaveLength(3);
    expect(searchWorkbook(wb, 'a', settings({ selectionOnly: true }), scope(0, sel)).matches).toHaveLength(1);
    expect(searchWorkbook(wb, 'a', settings({ allSheets: true }), scope(0)).matches.map((m) => m.sheet)).toEqual([0, 0, 0, 1]);
    expect(toFindOptions(settings({ selectionOnly: true, allSheets: true }), scope(0, sel)).within).toBe('sheet');
  });

  it('collects highlight keys per sheet', () => {
    const wb = workbookOf(sheetFromRows([['a', 'x']], 'One'), sheetFromRows([['a']], 'Two'));
    const { matches } = searchWorkbook(wb, 'a', settings({ allSheets: true }), scope(0));
    expect([...hitKeysForSheet(matches, 0)]).toEqual(['0:0']);
    expect([...hitKeysForSheet(matches, 1)]).toEqual(['0:0']);
  });
});

describe('replace', () => {
  it('replaces constants AND formulas in one undo step', () => {
    const wb = workbookOf(sheetFromRows([['B3', 'v', 1200], ['=SUM(B3:B6)', '=B3*2', 'B3x']]));
    const history = new WorkbookHistory(10);
    const before = JSON.stringify(wb);
    const plan = planReplaceAll(wb, 'B3', 'B4', settings(), scope());
    expect(summarizePlan(plan)).toMatchObject({ cells: 4 });
    history.push(wb);
    const written = applyReplacePlan(wb, plan);
    recalculateWorkbook(wb);
    expect(written).toBe(4);
    expect(getCell(wb.sheets[0], 0, 0)?.raw).toBe('B4');
    expect(getCell(wb.sheets[0], 1, 0)?.raw).toBe('=SUM(B4:B6)');
    expect(getCell(wb.sheets[0], 1, 1)?.raw).toBe('=B4*2');

    const restored = history.undo(wb);
    expect(restored).not.toBeNull();
    expect(JSON.stringify(restored)).toBe(before);
  });

  it('re-parses numbers after replacing digits', () => {
    const wb = workbookOf(sheetFromRows([[1200, 'x']]));
    const plan = planReplaceAll(wb, '1200', '1300', settings(), scope());
    applyReplacePlan(wb, plan);
    expect(getCell(wb.sheets[0], 0, 0)?.value).toBe(1300);
  });

  it('only replaces the current cell when it is a match', () => {
    const wb = threeMatchBook();
    const { matches } = searchWorkbook(wb, 'apple', settings(), scope());
    const opts = toFindOptions(settings(), scope());
    expect(planReplaceCurrent(wb, matches, toPosition(0, 2, 1), 'apple', 'fig', opts)).toBeNull();
    const plan = planReplaceCurrent(wb, matches, toPosition(0, 0, 2), 'apple', 'fig', opts)!;
    applyReplacePlan(wb, plan);
    expect(getCell(wb.sheets[0], 0, 2)?.raw).toBe('fig pie');
    expect(getCell(wb.sheets[0], 0, 0)?.raw).toBe('apple');
  });

  it('keeps `$&` in the replacement literal and allows an empty replacement', () => {
    const wb = workbookOf(sheetFromRows([['cost x']]));
    applyReplacePlan(wb, planReplaceAll(wb, 'x', '$&$&', settings(), scope()));
    expect(getCell(wb.sheets[0], 0, 0)?.raw).toBe('cost $&$&');
    applyReplacePlan(wb, planReplaceAll(wb, ' $&$&', '', settings(), scope()));
    expect(getCell(wb.sheets[0], 0, 0)?.raw).toBe('cost');
  });

  it('reports display-only matches as skipped and never edits formula results', () => {
    const wb = workbookOf(sheetFromRows([[2, 3, '=A1+B1']]));
    const plan = planReplaceAll(wb, '5', '9', settings({ inFormulas: false }), scope());
    expect(plan.edits).toEqual([]);
    expect(summarizePlan(plan).skipped).toBe(1);
  });
});
