/**
 * Font size control of the slide ribbon / inspector: an editable number field next to a list button (a native
 * datalist is not reliable in the Android WebView, so the list is our own popover). Enter / blur commits, Arrow Up/Down
 * steps through the list, bad input snaps back to the current size.
 */
import { t } from '../../hop-i18n';
import { formatFontSize as formatSize, parseFontSizeInput as parseSizeInput, sizeChoicesWith } from '../model/slide-text-style';
import { createSlidePopover, type SlidePopover } from './slide-popover';

export interface SizeControlState {
  /** null when the selection has no text object */
  size: number | null;
  mixed: boolean;
  disabled: boolean;
}

export interface SizeControl {
  element: HTMLElement;
  input: HTMLInputElement;
  setState(state: SizeControlState): void;
  focus(): void;
  destroy(): void;
}

export function createSizeControl(onCommit: (size: number) => void): SizeControl {
  const wrap = document.createElement('span');
  wrap.className = 'hop-sl-sizectl';
  const input = document.createElement('input');
  input.type = 'text';
  input.className = 'hop-sl-sizeinput';
  input.dataset.slAction = 'font-size';
  input.inputMode = 'decimal';
  input.autocomplete = 'off';
  input.title = t('hop.slidePolish.fontSizeTip');
  input.setAttribute('aria-label', t('hop.slidePolish.fontSize'));
  input.placeholder = t('hop.slidePolish.mixedSize');
  const caret = document.createElement('button');
  caret.type = 'button';
  caret.className = 'hop-sl-sizebtn';
  caret.dataset.slAction = 'font-size-list';
  caret.textContent = '▾';
  caret.title = t('hop.slidePolish.fontSizeOpen');
  caret.setAttribute('aria-label', t('hop.slidePolish.fontSizeOpen'));
  caret.setAttribute('aria-haspopup', 'listbox');
  caret.setAttribute('aria-expanded', 'false');
  wrap.append(input, caret);

  let state: SizeControlState = { size: null, mixed: false, disabled: true };

  const showCurrent = () => {
    input.value = state.size === null || state.mixed ? '' : formatSize(state.size);
  };
  const commit = (size: number) => {
    if (!state.mixed && state.size !== null && Math.abs(state.size - size) < 0.001) return;
    onCommit(size);
  };

  const popover: SlidePopover = createSlidePopover({
    anchor: caret,
    label: t('hop.slidePolish.fontSizeList'),
    className: 'hop-sl-sizepop',
    width: 120,
    maxHeight: 320,
    onOpen: () => renderList(),
  });

  function renderList() {
    const panel = popover.element;
    panel.textContent = '';
    const listbox = document.createElement('div');
    listbox.className = 'hop-sl-popover-list';
    listbox.setAttribute('role', 'listbox');
    listbox.setAttribute('aria-label', t('hop.slidePolish.fontSizeList'));
    for (const size of sizeChoicesWith(state.size)) {
      const row = document.createElement('button');
      row.type = 'button';
      row.className = 'hop-sl-popover-row hop-sl-size-row';
      row.setAttribute('role', 'option');
      row.dataset.size = String(size);
      const selected = !state.mixed && state.size === size;
      row.setAttribute('aria-selected', String(selected));
      row.textContent = formatSize(size);
      row.addEventListener('click', () => {
        popover.close();
        commit(size);
      });
      listbox.appendChild(row);
    }
    panel.appendChild(listbox);
    const current = listbox.querySelector<HTMLElement>('[aria-selected="true"]');
    window.setTimeout(() => (current ?? (listbox.firstElementChild as HTMLElement | null))?.focus({ preventScroll: true }), 0);
    current?.scrollIntoView({ block: 'center' });
  }

  popover.element.addEventListener('keydown', (e) => {
    const rows = Array.from(popover.element.querySelectorAll<HTMLElement>('.hop-sl-size-row'));
    const at = rows.indexOf(document.activeElement as HTMLElement);
    if (e.key === 'ArrowDown') { e.preventDefault(); rows[Math.min(rows.length - 1, at + 1)]?.focus(); }
    else if (e.key === 'ArrowUp') { e.preventDefault(); rows[Math.max(0, at - 1)]?.focus(); }
  });

  const step = (direction: 1 | -1) => {
    const base = parseSizeInput(input.value) ?? state.size;
    if (base === null) return;
    const choices = sizeChoicesWith(base);
    const next = direction > 0 ? choices.find((c) => c > base) : [...choices].reverse().find((c) => c < base);
    if (next !== undefined) commit(next);
  };

  const submit = () => {
    const parsed = parseSizeInput(input.value);
    if (parsed === null) {
      showCurrent();
      return;
    }
    input.value = formatSize(parsed);
    commit(parsed);
  };

  input.addEventListener('keydown', (e) => {
    if (e.isComposing) return;
    if (e.key === 'Enter') { e.preventDefault(); submit(); }
    else if (e.key === 'ArrowUp') { e.preventDefault(); step(1); }
    else if (e.key === 'ArrowDown') { e.preventDefault(); step(-1); }
    else if (e.key === 'Escape') { showCurrent(); input.blur(); }
  });
  input.addEventListener('change', submit);
  input.addEventListener('focus', () => input.select());
  caret.addEventListener('click', () => (popover.isOpen() ? popover.close() : popover.open()));

  return {
    element: wrap,
    input,
    setState(next) {
      state = next;
      input.disabled = next.disabled;
      caret.disabled = next.disabled;
      if (document.activeElement !== input) showCurrent();
      if (next.disabled) popover.close();
    },
    focus: () => input.focus({ preventScroll: true }),
    destroy: () => popover.destroy(),
  };
}
