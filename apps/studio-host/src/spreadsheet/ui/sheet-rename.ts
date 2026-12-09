import { t } from '../../hop-i18n';
import { MAX_SHEET_NAME_LENGTH, renameSheet, validateSheetName, type SheetNameError } from '../engine/sheet-name';
import type { SheetHostContext } from './sheet-host-context';

export type RenameTranslate = (key: string, params?: Record<string, string | number>) => string;

const ERROR_KEYS: Record<SheetNameError, string> = {
  empty: 'hop.sheetRename.empty',
  tooLong: 'hop.sheetRename.tooLong',
  invalidChars: 'hop.sheetRename.invalidChars',
  edgeQuote: 'hop.sheetRename.edgeQuote',
  duplicate: 'hop.sheetRename.duplicate',
};

/** The message shown next to the rename box for a rejected name (pure; the translator is injected). */
export function sheetNameErrorMessage(error: SheetNameError, translate: RenameTranslate): string {
  return translate(ERROR_KEYS[error], { max: MAX_SHEET_NAME_LENGTH, chars: '[ ] : * ? / \\' });
}

export interface SheetRenamer {
  /**
   * Replaces the tab of sheet `index` with an in-app text box (no `window.prompt`, which Android
   * WebViews swallow). The tab is looked up in the row at call time: a double-click arrives on a tab
   * the first click's repaint already replaced.
   */
  begin(index: number): void;
  /** While true the tab row must not be rebuilt (it would drop the box and its focus). */
  isActive(): boolean;
}

// Themed through the shared tokens; kept inline because the sheet stylesheet is owned elsewhere.
const WRAP_STYLE = 'display:inline-flex;align-items:center;gap:8px;flex:0 0 auto;';
const INPUT_STYLE = [
  'font:inherit;font-size:12px;font-weight:600;min-height:26px;box-sizing:border-box;padding:3px 8px;',
  'border-radius:6px;border:2px solid var(--sh-accent-solid, var(--hop-sheet-accent-solid, #217346));',
  'background:var(--ui-surface, #ffffff);color:inherit;',
].join('');
const ERROR_STYLE = 'font-size:11px;font-weight:600;color:var(--hop-danger, #b91c1c);white-space:nowrap;';

interface RenameBox {
  wrap: HTMLElement;
  input: HTMLInputElement;
  error: HTMLElement;
}

function buildRenameBox(index: number, name: string): RenameBox {
  const wrap = document.createElement('span');
  wrap.className = 'hop-sh-sheet-rename';
  wrap.style.cssText = WRAP_STYLE;
  const input = document.createElement('input');
  input.type = 'text';
  input.className = 'hop-sh-sheet-rename-input';
  input.dataset.shRenameInput = String(index);
  input.value = name;
  input.autocomplete = 'off';
  input.spellcheck = false;
  input.enterKeyHint = 'done';
  input.style.cssText = INPUT_STYLE;
  input.style.width = `${Math.max(12, Math.min(34, name.length + 4))}ch`;
  input.setAttribute('aria-label', t('hop.sheetRename.label'));
  const error = document.createElement('span');
  error.className = 'hop-sh-sheet-rename-error';
  error.dataset.shRenameError = '';
  error.setAttribute('role', 'alert');
  error.style.cssText = ERROR_STYLE;
  wrap.append(input, error);
  return { wrap, input, error };
}

function isImeKey(event: KeyboardEvent): boolean {
  return event.isComposing || event.keyCode === 229;
}

/**
 * Inline sheet-name editor: Enter confirms, Escape cancels, a rejected name keeps the box open with
 * the reason beside it (empty, longer than 31 characters, `[ ] : * ? / \`, already used). Leaving the
 * box confirms a valid name and otherwise drops the change with a toast.
 */
export function createSheetRenamer(ctx: SheetHostContext, tabsRow: HTMLElement, restoreTabs: () => void): SheetRenamer {
  let current: { wrap: HTMLElement; input: HTMLInputElement; error: HTMLElement; index: number; done: boolean } | null = null;

  const finish = () => {
    if (!current) return;
    current.done = true;
    current.wrap.remove();
    current = null;
  };

  const reject = (error: SheetNameError) => {
    if (!current) return;
    current.error.textContent = sheetNameErrorMessage(error, t);
    current.input.setAttribute('aria-invalid', 'true');
    current.input.focus();
  };

  const commit = (): boolean => {
    const box = current;
    if (!box) return true;
    const { workbook } = ctx.state;
    const target = workbook.sheets[box.index];
    const error = target ? validateSheetName(workbook, box.input.value, box.index) : 'empty';
    if (error) {
      reject(error);
      return false;
    }
    const unchanged = box.input.value.trim() === target.name;
    finish();
    if (unchanged) {
      restoreTabs();
      return true;
    }
    ctx.commitHistory(); // one undo step: the name and every reference rewritten with it
    renameSheet(ctx.state.workbook, box.index, box.input.value);
    ctx.sync(false);
    return true;
  };

  const cancel = () => {
    finish();
    restoreTabs();
  };

  const leave = () => {
    if (!current || current.done) return;
    const box = current;
    const error = validateSheetName(ctx.state.workbook, box.input.value, box.index);
    if (error) {
      cancel();
      ctx.toast(sheetNameErrorMessage(error, t));
      return;
    }
    commit();
  };

  return {
    isActive: () => current !== null,
    begin(index) {
      if (current) return;
      const target = ctx.state.workbook.sheets[index];
      const tab = tabsRow.querySelector(`[data-sheet-index="${index}"]`);
      if (!target || !tab) return;
      const { wrap, input, error } = buildRenameBox(index, target.name);
      current = { wrap, input, error, index, done: false };
      input.addEventListener('input', () => {
        error.textContent = '';
        input.removeAttribute('aria-invalid');
      });
      input.addEventListener('keydown', (event) => {
        // Sheet shortcuts (arrows, Delete, Ctrl+Z ...) must not act on the grid while the name is typed.
        event.stopPropagation();
        if (isImeKey(event)) return;
        if (event.key === 'Enter') {
          event.preventDefault();
          commit();
        } else if (event.key === 'Escape') {
          event.preventDefault();
          cancel();
        }
      });
      input.addEventListener('blur', leave);
      tab.replaceWith(wrap);
      input.focus();
      input.select();
    },
  };
}
