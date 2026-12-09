import { describe, expect, it } from 'vitest';
import { cellKey, createEmptySheet, createWorkbook, getCell } from '../engine/workbook-model';
import { computeAutoSum, keyMovement, type Bounds } from './editor-math';
import { SheetEditorState } from './editor-state';

function makeState(rows = 4, cols = 3, limits = { maxRows: 30, maxCols: 15 }): SheetEditorState {
  const workbook = createWorkbook('t.xlsx', [createEmptySheet('S', 's')]);
  return new SheetEditorState(workbook, { rows, cols }, limits);
}

function raw(state: SheetEditorState, row: number, col: number): string | undefined {
  return getCell(state.sheet, row, col)?.raw;
}

describe('SheetEditorState undo', () => {
  it('undoes and redoes a typed value', () => {
    const state = makeState();
    state.commitCell(0, 0, '12');
    state.commitCell(0, 0, '34');
    expect(raw(state, 0, 0)).toBe('34');
    expect(state.undo()).toBe(true);
    expect(raw(state, 0, 0)).toBe('12');
    expect(state.redo()).toBe(true);
    expect(raw(state, 0, 0)).toBe('34');
    expect(state.canRedo()).toBe(false);
  });

  it('restores the grid size together with the cells (regression: undo of -row lost the bounds)', () => {
    const state = makeState(4, 3);
    state.commitCell(3, 1, '99');
    expect(state.resize(-1, 0)).toBe(true);
    expect(state.bounds).toEqual({ rows: 3, cols: 3 });
    expect(raw(state, 3, 1)).toBeUndefined();
    state.undo();
    expect(state.bounds).toEqual({ rows: 4, cols: 3 });
    expect(raw(state, 3, 1)).toBe('99');
    state.redo();
    expect(state.bounds).toEqual({ rows: 3, cols: 3 });
  });

  it('restores bounds after growing by +column and by paste', () => {
    const state = makeState(2, 2);
    state.resize(0, 1);
    state.undo();
    expect(state.bounds).toEqual({ rows: 2, cols: 2 });
    state.pasteMatrix([['a', 'b', 'c', 'd']]);
    expect(state.bounds.cols).toBe(4);
    state.undo();
    expect(state.bounds).toEqual({ rows: 2, cols: 2 });
  });

  it('clamps the selection when undo shrinks the grid', () => {
    const state = makeState(2, 2);
    state.resize(2, 0);
    state.select({ row: 3, col: 1 }, { row: 3, col: 1 });
    state.undo();
    expect(state.active).toEqual({ row: 1, col: 1 });
  });

  it('keeps at most `historyLimit` undo steps', () => {
    const state = makeState();
    for (let i = 0; i < 100; i += 1) state.commitCell(0, 0, String(i));
    let steps = 0;
    while (state.undo()) steps += 1;
    expect(steps).toBe(60);
  });

  it('a new edit clears the redo stack', () => {
    const state = makeState();
    state.commitCell(0, 0, '1');
    state.undo();
    expect(state.canRedo()).toBe(true);
    state.commitCell(0, 1, '2');
    expect(state.canRedo()).toBe(false);
  });

  it('undo with nothing to undo is a no-op', () => {
    const state = makeState();
    expect(state.undo()).toBe(false);
    expect(state.redo()).toBe(false);
  });

  it('replaceContent is one undoable step; reset drops the history', () => {
    const state = makeState(2, 2);
    state.commitCell(0, 0, 'x');
    const next = createWorkbook('n.xlsx', [createEmptySheet('N', 'n')]);
    state.replaceContent(next, { rows: 5, cols: 4 });
    expect(state.bounds).toEqual({ rows: 5, cols: 4 });
    state.undo();
    expect(state.bounds).toEqual({ rows: 2, cols: 2 });
    expect(raw(state, 0, 0)).toBe('x');
    state.reset(next, { rows: 1, cols: 1 });
    expect(state.canUndo()).toBe(false);
  });
});

describe('SheetEditorState editing', () => {
  it('commitEdit writes the text, moves, and creates one undo step', () => {
    const state = makeState();
    state.beginEdit('=1+2');
    expect(state.commitEdit(1, 0)).toBe(true);
    expect(raw(state, 0, 0)).toBe('=1+2');
    expect(state.active).toEqual({ row: 1, col: 0 });
    state.recalc();
    expect(getCell(state.sheet, 0, 0)?.value).toBe(3);
    state.undo();
    expect(raw(state, 0, 0)).toBeUndefined();
  });

  it('commitEdit of unchanged text adds no undo step (focusing the formula bar is not an edit)', () => {
    const state = makeState();
    state.commitCell(0, 0, 'abc');
    state.select({ row: 0, col: 0 }, { row: 0, col: 0 });
    state.beginEdit();
    state.commitEdit();
    state.undo();
    expect(raw(state, 0, 0)).toBeUndefined();
  });

  it('commitEdit without an edit does nothing', () => {
    const state = makeState();
    expect(state.commitEdit(1, 0)).toBe(false);
    expect(state.active).toEqual({ row: 0, col: 0 });
  });

  it('clearing a plain cell removes it, clearing a styled cell keeps the style', () => {
    const state = makeState();
    state.commitCell(0, 0, 'x');
    state.commitCell(0, 0, '');
    expect(getCell(state.sheet, 0, 0)).toBeUndefined();
    state.setStyle({ bold: true });
    state.commitCell(0, 0, 'y');
    state.commitCell(0, 0, '');
    expect(getCell(state.sheet, 0, 0)?.style?.bold).toBe(true);
  });

  it('infers a number format once and keeps an explicit one', () => {
    const state = makeState();
    state.commitCell(0, 0, '12%');
    expect(getCell(state.sheet, 0, 0)?.style?.numFmt).toBeDefined();
    expect(getCell(state.sheet, 0, 0)?.value).toBeCloseTo(0.12);
  });

  it('selection helpers stay inside the bounds', () => {
    const state = makeState(3, 3);
    state.select({ row: 99, col: 99 }, { row: -5, col: 0 });
    expect(state.range()).toEqual({ startRow: 0, startCol: 0, endRow: 2, endCol: 2 });
    state.move(-9, -9, false);
    expect(state.active).toEqual({ row: 0, col: 0 });
  });

  it('setStyle and toggleStyle apply to the selection with one undo step', () => {
    const state = makeState();
    state.select({ row: 1, col: 1 }, { row: 0, col: 0 });
    state.toggleStyle('bold');
    expect(getCell(state.sheet, 1, 1)?.style?.bold).toBe(true);
    expect(getCell(state.sheet, 0, 1)?.style?.bold).toBe(true);
    state.undo();
    expect(getCell(state.sheet, 1, 1)?.style?.bold).toBeUndefined();
  });
});

describe('SheetEditorState size', () => {
  it('prune drops cells and merges outside the bounds', () => {
    const state = makeState(4, 4);
    state.commitCell(3, 3, 'z');
    state.select({ row: 2, col: 2 }, { row: 3, col: 3 });
    state.toggleMerge();
    state.select({ row: 0, col: 0 }, { row: 1, col: 1 });
    state.toggleMerge();
    state.resize(-1, -1);
    expect(state.bounds).toEqual({ rows: 3, cols: 3 });
    expect(getCell(state.sheet, 3, 3)).toBeUndefined();
    expect(state.sheet.merges).toEqual([{ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }]);
  });

  it('resize respects the limits and reports no change', () => {
    const state = makeState(30, 15);
    expect(state.resize(1, 1)).toBe(false);
    const small = makeState(1, 1);
    expect(small.resize(-1, -1)).toBe(false);
    expect(small.bounds).toEqual({ rows: 1, cols: 1 });
  });

  it('pasteMatrix grows the grid up to the limits and counts only written cells', () => {
    const state = makeState(2, 2, { maxRows: 3, maxCols: 3 });
    state.select({ row: 1, col: 1 }, { row: 1, col: 1 });
    const written = state.pasteMatrix([
      ['a', 'b', 'c'],
      ['d', 'e', 'f'],
      ['g', 'h', 'i'],
    ]);
    expect(state.bounds).toEqual({ rows: 3, cols: 3 });
    expect(written).toBe(4);
    expect(raw(state, 2, 2)).toBe('e');
    expect(state.pasteMatrix([])).toBe(0);
  });
});

describe('autosum', () => {
  it('sums the numbers above the active cell', () => {
    const state = makeState(4, 2);
    state.commitCell(0, 0, '1');
    state.commitCell(1, 0, '2');
    state.recalc();
    state.select({ row: 2, col: 0 }, { row: 2, col: 0 });
    expect(state.autoSum()).toBe(true);
    expect(raw(state, 2, 0)).toBe('=SUM(A1:A2)');
  });

  it('sums a selected range into the cell below it', () => {
    const sheet = createEmptySheet('S', 's');
    sheet.cells[cellKey(0, 0)] = { raw: '1', value: 1 };
    sheet.cells[cellKey(1, 0)] = { raw: '2', value: 2 };
    expect(computeAutoSum(sheet, { startRow: 0, startCol: 0, endRow: 1, endCol: 0 }, { row: 1, col: 0 }, { rows: 4, cols: 1 })).toEqual({
      target: { row: 2, col: 0 },
      range: 'A1:A2',
    });
  });

  it('asks the user for the range when there is nothing to sum or no room', () => {
    const state = makeState(2, 2);
    expect(state.autoSum()).toBe(false);
    const sheet = createEmptySheet('S', 's');
    const bounds: Bounds = { rows: 2, cols: 1 };
    expect(computeAutoSum(sheet, { startRow: 0, startCol: 0, endRow: 1, endCol: 0 }, { row: 1, col: 0 }, bounds)).toBeNull();
  });
});

describe('keyMovement', () => {
  it('maps navigation keys', () => {
    expect(keyMovement('Enter', false)).toEqual({ dr: 1, dc: 0, extend: false });
    expect(keyMovement('Enter', true)).toEqual({ dr: -1, dc: 0, extend: false });
    expect(keyMovement('Tab', true)).toEqual({ dr: 0, dc: -1, extend: false });
    expect(keyMovement('ArrowRight', true)).toEqual({ dr: 0, dc: 1, extend: true });
    expect(keyMovement('a', false)).toBeNull();
  });
});
