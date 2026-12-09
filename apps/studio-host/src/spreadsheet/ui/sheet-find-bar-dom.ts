import { t } from '../../hop-i18n';
import type { FindSettings } from '../engine/find-session';

type ToggleKey = keyof FindSettings;

const CHIP_ORDER: ReadonlyArray<readonly [ToggleKey, () => string]> = [
  ['matchCase', () => t('hop.findReplaceSheet.matchCase')],
  ['wholeCell', () => t('hop.findReplaceSheet.wholeCell')],
  ['inFormulas', () => t('hop.findReplaceSheet.inFormulas')],
  ['allSheets', () => t('hop.findReplaceSheet.allSheets')],
  ['selectionOnly', () => t('hop.findReplaceSheet.selectionOnly')],
];

export interface FindBarDom {
  element: HTMLDivElement;
  toggleReplace: HTMLButtonElement;
  findInput: HTMLInputElement;
  replaceInput: HTMLInputElement;
  replaceRow: HTMLDivElement;
  counter: HTMLSpanElement;
  prev: HTMLButtonElement;
  next: HTMLButtonElement;
  close: HTMLButtonElement;
  replace: HTMLButtonElement;
  replaceAll: HTMLButtonElement;
  chips: Record<ToggleKey, HTMLButtonElement>;
}

function button(className: string, label: string, title: string): HTMLButtonElement {
  const b = document.createElement('button');
  b.type = 'button';
  b.className = className;
  b.textContent = label;
  b.title = title;
  b.setAttribute('aria-label', title);
  // Keep the text caret in the input: pressing a bar button must not steal focus first.
  b.addEventListener('mousedown', (e) => e.preventDefault());
  return b;
}

function input(className: string, placeholder: string): HTMLInputElement {
  const el = document.createElement('input');
  el.type = 'text';
  el.className = className;
  el.placeholder = placeholder;
  el.setAttribute('aria-label', placeholder);
  el.autocomplete = 'off';
  el.spellcheck = false;
  return el;
}

function row(className: string, ...children: HTMLElement[]): HTMLDivElement {
  const el = document.createElement('div');
  el.className = className;
  el.append(...children);
  return el;
}

function buildChips(): Record<ToggleKey, HTMLButtonElement> {
  const chips = {} as Record<ToggleKey, HTMLButtonElement>;
  for (const [key, label] of CHIP_ORDER) {
    const chip = button('hop-sh-find-chip', label(), label());
    chip.dataset.findOption = key;
    chip.setAttribute('aria-pressed', 'false');
    chips[key] = chip;
  }
  return chips;
}

/** Static DOM of the find bar; all behavior lives in `sheet-find-bar.ts`. */
export function buildFindBarDom(): FindBarDom {
  const toggleReplace = button('hop-sh-find-toggle', '▸', t('hop.findReplaceSheet.toggleReplace'));
  toggleReplace.setAttribute('aria-expanded', 'false');
  const findInput = input('hop-sh-find-input', t('hop.findReplaceSheet.findPlaceholder'));
  const counter = document.createElement('span');
  counter.className = 'hop-sh-find-counter';
  counter.setAttribute('aria-live', 'polite');
  const prev = button('hop-sh-pill hop-sh-find-prev', '↑', t('hop.findReplaceSheet.prev'));
  const next = button('hop-sh-pill hop-sh-find-next', '↓', t('hop.findReplaceSheet.next'));
  const close = button('hop-sh-pill hop-sh-find-close', '×', t('hop.findReplaceSheet.close'));
  const replaceInput = input('hop-sh-replace-input', t('hop.findReplaceSheet.replacePlaceholder'));
  const replace = button('hop-sh-pill hop-sh-find-replace', t('hop.findReplaceSheet.replace'), t('hop.findReplaceSheet.replace'));
  const replaceAll = button('hop-sh-pill hop-sh-find-replace-all', t('hop.findReplaceSheet.replaceAll'), t('hop.findReplaceSheet.replaceAll'));
  const replaceRow = row('hop-sh-find-row hop-sh-replace-row', replaceInput, replace, replaceAll);
  replaceRow.hidden = true;
  const chips = buildChips();

  const element = document.createElement('div');
  element.className = 'hop-sh-find-bar';
  element.hidden = true;
  element.setAttribute('role', 'search');
  element.setAttribute('aria-label', t('hop.findReplaceSheet.title'));
  element.append(
    row('hop-sh-find-row hop-sh-find-main', toggleReplace, findInput, counter, prev, next, close),
    replaceRow,
    row('hop-sh-find-opts', ...Object.values(chips)),
  );
  return { element, toggleReplace, findInput, replaceInput, replaceRow, counter, prev, next, close, replace, replaceAll, chips };
}
