import { t } from '../../hop-i18n';
import { formatCellRef, formatRangeRef, parseRangeRef } from '../engine/cell-ref';
import { FUNCTION_CATALOG } from '../engine/formula-functions';
import { extractFormulaRefs } from '../engine/formula-parser';
import { getCell } from '../engine/workbook-model';
import type { EditActions } from './sheet-edit-actions';
import type { SheetHostContext } from './sheet-host-context';

export interface FormulaBarController {
  element: HTMLElement;
  keypadButton: HTMLButtonElement;
  /** Name box + formula text + reference chips follow the selection / edit state. */
  sync(): void;
  /** Reference chips and the formula input mirror the in-progress edit text. */
  mirrorEditText(text: string): void;
  focusInput(): void;
  setInputValue(text: string): void;
}

function button(className: string, text: string, title: string): HTMLButtonElement {
  const btn = document.createElement('button');
  btn.type = 'button';
  btn.className = className;
  btn.textContent = text;
  btn.title = title;
  return btn;
}

export function createFormulaBar(ctx: SheetHostContext, edit: EditActions): FormulaBarController {
  const { state } = ctx;
  const element = document.createElement('div');
  element.className = 'hop-sh-formula-bar';

  const nameBox = document.createElement('input');
  nameBox.id = 'hop-sh-name-box';
  nameBox.type = 'text';
  nameBox.className = 'hop-sh-name-box';
  nameBox.value = 'A1';
  nameBox.setAttribute('aria-label', t('hop.sheet.nameBox'));
  nameBox.addEventListener('keydown', (e) => {
    if (e.key !== 'Enter') return;
    e.preventDefault();
    const parsed = parseRangeRef(nameBox.value.trim());
    if (!parsed) return;
    state.active = { row: parsed.startRow, col: parsed.startCol };
    state.anchor = { row: parsed.endRow, col: parsed.endCol };
    state.selectedChartId = null;
    ctx.sync(true);
    // Like the find bar: after jumping, the keyboard works on the grid, not on the Name Box.
    ctx.parts.grid?.scrollEl.focus({ preventScroll: true });
  });

  const fxBtn = button('hop-sh-fx-btn', 'fx', t('hop.sheet.tabFormulas'));
  const refChips = document.createElement('div');
  refChips.className = 'hop-sh-ref-chips';

  const input = document.createElement('input');
  input.id = 'hop-sh-formula-input';
  input.type = 'text';
  input.className = 'hop-sh-formula-input';
  input.placeholder = t('hop.sheet.formulaPlaceholder');

  const fnAc = document.createElement('div');
  fnAc.id = 'hop-sh-fn-ac';
  fnAc.className = 'hop-sh-fn-ac';
  fnAc.hidden = true;

  const keypadButton = button('hop-sh-fx-btn', '🔢', t('hop.sheet.keypad'));
  keypadButton.id = 'hop-sh-keypad-toggle';

  const syncChips = (text: string) => {
    refChips.replaceChildren();
    if (!text.startsWith('=')) return;
    for (const span of extractFormulaRefs(text).slice(0, 5)) {
      const chip = document.createElement('span');
      chip.className = 'hop-sh-ref-chip';
      chip.style.borderColor = span.color;
      chip.style.color = span.color;
      chip.textContent = span.sheet ? `${span.sheet}!${span.range}` : span.range;
      refChips.appendChild(chip);
    }
  };

  const pickFunction = (prefix: string, fnName: string) => {
    state.editText = `${prefix}${fnName}(`;
    fnAc.hidden = true;
    input.value = state.editText;
    ctx.parts.grid?.syncEditorValue();
    input.focus();
  };

  const renderAutocomplete = (val: string) => {
    const match = /([A-Za-z]+)$/.exec(val.startsWith('=') ? val.slice(1) : '');
    const hits = match && val.startsWith('=')
      ? FUNCTION_CATALOG.filter((f) => f.name.startsWith(match[1].toUpperCase())).slice(0, 7)
      : [];
    if (!match || hits.length === 0) {
      fnAc.hidden = true;
      return;
    }
    fnAc.replaceChildren();
    for (const fn of hits) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'hop-sh-fn-item';
      const sig = document.createElement('strong');
      sig.textContent = fn.signature;
      const desc = document.createElement('span');
      desc.textContent = ctx.lang() === 'en' ? fn.descEn : fn.descKo;
      btn.append(sig, desc);
      btn.addEventListener('mousedown', (e) => {
        e.preventDefault();
        pickFunction(val.slice(0, val.length - match[1].length), fn.name);
      });
      fnAc.appendChild(btn);
    }
    fnAc.hidden = false;
  };

  fxBtn.addEventListener('click', () => {
    state.editing = true;
    if (!state.editText.startsWith('=')) state.editText = `=${state.editText}`;
    ctx.sync(false);
    renderAutocomplete('=');
    input.focus();
  });
  input.addEventListener('focus', () => {
    if (state.editing) return;
    state.editing = true;
    state.editText = getCell(ctx.sheet(), state.active.row, state.active.col)?.raw ?? '';
    ctx.parts.grid?.render();
  });
  input.addEventListener('input', () => {
    state.editing = true;
    state.editText = input.value;
    ctx.parts.grid?.syncEditorValue();
    renderAutocomplete(state.editText);
  });
  input.addEventListener('keydown', (e) => {
    if (e.isComposing) return;
    if (e.key === 'Enter') {
      e.preventDefault();
      fnAc.hidden = true;
      edit.commitActiveEdit(1, 0);
    } else if (e.key === 'Escape') {
      e.preventDefault();
      fnAc.hidden = true;
      edit.cancelEdit();
    }
  });

  element.append(nameBox, fxBtn, refChips, input, keypadButton, fnAc);

  return {
    element,
    keypadButton,
    sync() {
      const rng = ctx.currentRange();
      nameBox.value =
        rng.startRow === rng.endRow && rng.startCol === rng.endCol
          ? formatCellRef(rng.startRow, rng.startCol)
          : formatRangeRef(rng.startRow, rng.startCol, rng.endRow, rng.endCol);
      const text = state.editing ? state.editText : getCell(ctx.sheet(), state.active.row, state.active.col)?.raw ?? '';
      input.value = text;
      syncChips(text);
    },
    mirrorEditText(text) {
      input.value = text;
      syncChips(text);
    },
    focusInput: () => input.focus(),
    setInputValue: (text) => {
      input.value = text;
    },
  };
}
