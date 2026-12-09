/** Name box + fx button + formula input of the side sheet. */
import { t } from '../../hop-i18n';
import { formatCellRef, formatRangeRef, parseRangeRef } from '../engine/cell-ref';
import { getCell } from '../engine/workbook-model';
import type { SheetEditorState } from './editor-state';

export interface FormulaBarHost {
  readonly state: SheetEditorState;
  /** Recalculate and redraw everything. */
  refresh(scrollIntoView?: boolean): void;
  /** Redraw only the grid (the cell editor overlay). */
  redrawGrid(): void;
  /** Push `state.editText` into the grid's in-cell editor. */
  syncCellEditor(): void;
  /** Move the keyboard to the grid (after a Name Box jump, typing must go to the cell, not the box). */
  focus(): void;
}

export interface FormulaBarHandle {
  element: HTMLElement;
  input: HTMLInputElement;
  sync(): void;
  /** In-cell editor typed something: mirror it. */
  setText(text: string): void;
}

function createNameBox(idPrefix: string, host: FormulaBarHost): HTMLInputElement {
  const { state } = host;
  const nameBox = document.createElement('input');
  nameBox.id = `${idPrefix}-name-box`;
  nameBox.type = 'text';
  nameBox.className = 'hop-sh-name-box';
  nameBox.value = 'A1';
  nameBox.setAttribute('aria-label', t('hop.sheet.nameBox'));
  nameBox.addEventListener('keydown', (event) => {
    if (event.key !== 'Enter') return;
    event.preventDefault();
    const parsed = parseRangeRef(nameBox.value.trim());
    if (!parsed) return;
    state.select({ row: parsed.startRow, col: parsed.startCol }, { row: parsed.endRow, col: parsed.endCol });
    host.refresh();
    host.focus();
  });
  return nameBox;
}

function createFormulaInput(idPrefix: string, host: FormulaBarHost): HTMLInputElement {
  const { state } = host;
  const input = document.createElement('input');
  input.id = `${idPrefix}-formula-input`;
  input.type = 'text';
  input.className = 'hop-sh-formula-input';
  input.placeholder = t('hop.sheet.formulaPlaceholder');
  input.addEventListener('focus', () => {
    if (state.editing) return;
    state.beginEdit();
    host.redrawGrid();
  });
  input.addEventListener('input', () => {
    state.editing = true;
    state.editText = input.value;
    host.syncCellEditor();
  });
  input.addEventListener('keydown', (event) => {
    event.stopPropagation();
    if (event.key === 'Enter') {
      event.preventDefault();
      state.commitEdit(1, 0);
      host.refresh(true);
    } else if (event.key === 'Escape') {
      event.preventDefault();
      state.cancelEdit();
      host.refresh();
    }
  });
  return input;
}

export function createFormulaBar(idPrefix: string, host: FormulaBarHost): FormulaBarHandle {
  const { state } = host;
  const element = document.createElement('div');
  element.className = 'hop-sh-formula-bar';
  const nameBox = createNameBox(idPrefix, host);
  const input = createFormulaInput(idPrefix, host);
  const fx = document.createElement('button');
  fx.type = 'button';
  fx.className = 'hop-sh-fx-btn';
  fx.textContent = 'fx';
  fx.addEventListener('click', () => {
    state.editing = true;
    if (!state.editText.startsWith('=')) state.editText = `=${state.editText}`;
    host.refresh();
    input.focus();
  });
  element.append(nameBox, fx, input);
  return {
    element,
    input,
    sync() {
      const rng = state.range();
      nameBox.value =
        rng.startRow === rng.endRow && rng.startCol === rng.endCol
          ? formatCellRef(rng.startRow, rng.startCol)
          : formatRangeRef(rng.startRow, rng.startCol, rng.endRow, rng.endCol);
      input.value = state.editing ? state.editText : getCell(state.sheet, state.active.row, state.active.col)?.raw ?? '';
    },
    setText(text) {
      input.value = text;
    },
  };
}
