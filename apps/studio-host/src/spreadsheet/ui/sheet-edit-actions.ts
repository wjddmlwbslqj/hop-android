import { formatRangeRef } from '../engine/cell-ref';
import { setCellFromUserInput } from '../engine/cell-edit';
import { addSheet, cellKey, getCell, GRID_MAX_COLS, GRID_MAX_ROWS, type Worksheet } from '../engine/workbook-model';
import type { SheetHostContext } from './sheet-host-context';

export interface EditActions {
  /** Commit the in-cell/formula-bar edit, optionally moving the cursor (Enter = 1,0 / Tab = 0,1). */
  commitActiveEdit(moveRow?: number, moveCol?: number): void;
  /** One undo step around `fn` applied to every selected cell. */
  applyToSelection(fn: (sheet: Worksheet, row: number, col: number) => void): void;
  autoSum(): void;
  /** Start editing the active cell (F2, fx button). `initialText` replaces the cell content. */
  beginEdit(initialText?: string): void;
  cancelEdit(): void;
  undo(): void;
  redo(): void;
  /** Move the cursor; `extend` keeps the anchor (Shift+Arrow). */
  moveActive(dRow: number, dCol: number, extend: boolean): void;
  /** Append a worksheet (one undo step) and select its A1. */
  addSheet(): void;
}

function clamp(value: number, max: number): number {
  return Math.max(0, Math.min(max - 1, value));
}

export function createEditActions(ctx: SheetHostContext): EditActions {
  const { state } = ctx;

  const commitActiveEdit = (moveRow = 0, moveCol = 0) => {
    if (!state.editing) return;
    const { row, col } = state.active;
    const raw = state.editText;
    state.editing = false;
    state.editText = '';

    ctx.commitHistory();
    setCellFromUserInput(ctx.sheet(), row, col, raw);

    if (moveRow !== 0 || moveCol !== 0) {
      state.active = { row: clamp(row + moveRow, GRID_MAX_ROWS), col: clamp(col + moveCol, GRID_MAX_COLS) };
      state.anchor = { ...state.active };
      state.selectedChartId = null;
    }
    ctx.sync(true);
  };

  const applyToSelection: EditActions['applyToSelection'] = (fn) => {
    ctx.commitHistory();
    const sheet = ctx.sheet();
    const rng = ctx.currentRange();
    for (let r = rng.startRow; r <= rng.endRow; r += 1) {
      for (let c = rng.startCol; c <= rng.endCol; c += 1) fn(sheet, r, c);
    }
    ctx.sync(false);
  };

  /** Range directly above (preferred) or left of the active cell that AutoSum should add up. */
  const adjacentSumRange = (): string => {
    const sheet = ctx.sheet();
    const { row, col } = state.active;
    let above = row - 1;
    while (above >= 0 && typeof getCell(sheet, above, col)?.value === 'number') above -= 1;
    if (above < row - 1) return formatRangeRef(above + 1, col, row - 1, col);
    let left = col - 1;
    while (left >= 0 && typeof getCell(sheet, row, left)?.value === 'number') left -= 1;
    return left < col - 1 ? formatRangeRef(row, left + 1, row, col - 1) : '';
  };

  const autoSum = () => {
    const rng = ctx.currentRange();
    const single = rng.startRow === rng.endRow && rng.startCol === rng.endCol;
    const sumRange = single ? adjacentSumRange() : formatRangeRef(rng.startRow, rng.startCol, rng.endRow, rng.endCol);
    if (!sumRange) {
      state.editing = true;
      state.editText = '=SUM(';
      ctx.sync(false);
      ctx.parts.formulaBar?.focusInput();
      return;
    }
    const targetRow = single ? rng.endRow : rng.endRow + 1;
    const targetCol = single ? rng.endCol : rng.startCol;
    ctx.commitHistory();
    ctx.sheet().cells[cellKey(targetRow, targetCol)] = { raw: `=SUM(${sumRange})`, value: null, style: { bold: true } };
    state.active = { row: targetRow, col: targetCol };
    state.anchor = { ...state.active };
    ctx.sync(true);
  };

  return {
    commitActiveEdit,
    applyToSelection,
    autoSum,
    beginEdit(initialText) {
      state.editing = true;
      state.editText = initialText ?? getCell(ctx.sheet(), state.active.row, state.active.col)?.raw ?? '';
      ctx.sync(false);
      ctx.parts.grid?.focusEditor();
    },
    cancelEdit() {
      state.editing = false;
      state.editText = '';
      ctx.sync(false);
    },
    undo() {
      const prev = ctx.history.undo(state.workbook);
      if (!prev) return;
      state.workbook = prev;
      ctx.touch();
      ctx.sync(false);
    },
    redo() {
      const next = ctx.history.redo(state.workbook);
      if (!next) return;
      state.workbook = next;
      ctx.touch();
      ctx.sync(false);
    },
    moveActive(dRow, dCol, extend) {
      state.active = { row: clamp(state.active.row + dRow, GRID_MAX_ROWS), col: clamp(state.active.col + dCol, GRID_MAX_COLS) };
      if (!extend) state.anchor = { ...state.active };
      // Moving the cursor leaves the chart object: Delete must clear cells again, not the chart.
      state.selectedChartId = null;
      ctx.sync(true);
    },
    addSheet() {
      ctx.commitHistory();
      addSheet(state.workbook);
      state.active = { row: 0, col: 0 };
      state.anchor = { row: 0, col: 0 };
      state.selectedChartId = null;
      ctx.sync(true);
    },
  };
}
