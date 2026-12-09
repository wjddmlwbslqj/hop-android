import { getCell } from '../engine/workbook-model';
import type { EditActions } from './sheet-edit-actions';
import type { FormulaBarController } from './sheet-formula-bar';
import type { SheetHostContext } from './sheet-host-context';
import { createSheetKeypad, type KeypadAction, type KeypadController } from './sheet-keypad';

const COMPACT_VIEWPORT_MAX_WIDTH = 820;

/** The on-screen number pad: edits the active cell without the system keyboard. */
export function wireKeypad(ctx: SheetHostContext, edit: EditActions, formulaBar: FormulaBarController): KeypadController {
  const { state } = ctx;
  const keypad: KeypadController = createSheetKeypad(
    (action: KeypadAction) => {
      if (action.type === 'keyboard') {
        keypad.toggle(false);
        formulaBar.keypadButton.classList.remove('is-active');
        ctx.parts.grid?.focusEditor();
        return;
      }
      if (action.type === 'sum') return edit.autoSum();
      if (action.type === 'enter') return edit.commitActiveEdit(1, 0);
      if (action.type === 'tab') return edit.commitActiveEdit(0, 1);
      if (!state.editing) {
        state.editing = true;
        state.editText = getCell(ctx.sheet(), state.active.row, state.active.col)?.raw ?? '';
      }
      if (action.type === 'backspace') state.editText = state.editText.slice(0, -1);
      else if (action.type === 'text') state.editText += action.value;
      formulaBar.setInputValue(state.editText);
      ctx.sync(false);
    },
    { id: 'hop-sh-keypad' },
  );
  formulaBar.keypadButton.addEventListener('click', () => {
    formulaBar.keypadButton.classList.toggle('is-active', keypad.toggle());
  });
  return keypad;
}

/** Phones and narrow windows open the pad by default (there the system keyboard hides the grid). */
export function wantsKeypadByDefault(platform: string): boolean {
  return platform === 'android' || (typeof window !== 'undefined' && window.innerWidth <= COMPACT_VIEWPORT_MAX_WIDTH);
}
