/**
 * Searchable font-family picker of the slide ribbon / inspector: a button showing the current family that opens a
 * popover with a search field and the grouped list (theme fonts, fonts of this deck, recommended, all). Typing an
 * unknown name offers "Use <name>". The list model is `model/slide-fonts.ts`; this file is DOM and keyboard only.
 */
import { t } from '../../hop-i18n';
import {
  customFontOption,
  filterFontGroups,
  type FontGroup,
  type FontGroupId,
  type FontOption,
} from '../model/slide-fonts';
import { createSlidePopover, type SlidePopover } from './slide-popover';

export interface FontPickerOptions {
  /** fresh groups on every open (the deck's own fonts change while editing) */
  getGroups(): FontGroup[];
  /** a family name, or one of the theme values of `slide-fonts.ts` */
  onPick(value: string): void;
}

export interface FontPickerState {
  family: string;
  mixed: boolean;
  disabled: boolean;
}

export interface FontPicker {
  element: HTMLElement;
  button: HTMLButtonElement;
  setState(state: FontPickerState): void;
  open(): void;
  close(): void;
  isOpen(): boolean;
  destroy(): void;
}

const GROUP_LABEL: Record<FontGroupId, string> = {
  theme: 'hop.slidePolish.groupTheme',
  deck: 'hop.slidePolish.groupDeck',
  recommended: 'hop.slidePolish.groupRecommended',
  all: 'hop.slidePolish.groupAll',
};

let pickerSeq = 0;

const cssFamily = (family: string): string => `"${family.replace(/["\\]/g, '')}", sans-serif`;
const finePointer = (): boolean => typeof window.matchMedia === 'function' && window.matchMedia('(pointer: fine)').matches;

function optionLabel(option: FontOption): string {
  if (option.theme === 'heading') return t('hop.slidePolish.themeHeading');
  if (option.theme === 'body') return t('hop.slidePolish.themeBody');
  return option.family;
}

export function createFontPicker(options: FontPickerOptions): FontPicker {
  const uid = `hop-sl-fp-${++pickerSeq}`;
  const wrap = document.createElement('span');
  wrap.className = 'hop-sl-fontpicker';
  const button = document.createElement('button');
  button.type = 'button';
  button.className = 'hop-sl-fontbtn';
  button.dataset.slAction = 'font-family';
  button.title = t('hop.slidePolish.fontFamilyTip');
  button.setAttribute('aria-haspopup', 'listbox');
  button.setAttribute('aria-expanded', 'false');
  const label = document.createElement('span');
  label.className = 'hop-sl-fontbtn-label';
  const caret = document.createElement('span');
  caret.className = 'hop-sl-fontbtn-caret';
  caret.setAttribute('aria-hidden', 'true');
  caret.textContent = '▾';
  button.append(label, caret);
  wrap.appendChild(button);

  const search = document.createElement('input');
  search.type = 'search';
  search.className = 'hop-sl-popover-search';
  search.autocomplete = 'off';
  search.spellcheck = false;
  search.placeholder = t('hop.slidePolish.fontSearchPlaceholder');
  search.setAttribute('aria-label', t('hop.slidePolish.fontSearchLabel'));
  search.setAttribute('role', 'combobox');
  search.setAttribute('aria-controls', `${uid}-list`);
  search.setAttribute('aria-expanded', 'true');
  search.setAttribute('aria-autocomplete', 'list');
  const list = document.createElement('div');
  list.id = `${uid}-list`;
  list.className = 'hop-sl-popover-list';
  list.setAttribute('role', 'listbox');
  list.setAttribute('aria-label', t('hop.slidePolish.fontListLabel'));

  let state: FontPickerState = { family: '', mixed: false, disabled: true };
  let allGroups: FontGroup[] = [];
  let rows: HTMLElement[] = [];
  let cursor = -1;

  const popover: SlidePopover = createSlidePopover({
    anchor: button,
    label: t('hop.slidePolish.fontFamily'),
    className: 'hop-sl-fontpop',
    width: 320,
    maxHeight: 380,
    onOpen: () => {
      allGroups = options.getGroups();
      search.value = '';
      render();
      if (finePointer()) window.setTimeout(() => search.focus({ preventScroll: true }), 0);
    },
  });
  popover.element.append(search, list);

  const pick = (option: FontOption) => {
    popover.close({ restoreFocus: true });
    options.onPick(option.value);
  };

  const setCursor = (next: number) => {
    cursor = rows.length === 0 ? -1 : (next + rows.length) % rows.length;
    rows.forEach((row, index) => row.classList.toggle('is-cursor', index === cursor));
    const active = rows[cursor];
    if (active) {
      search.setAttribute('aria-activedescendant', active.id);
      active.scrollIntoView({ block: 'nearest' });
    } else {
      search.removeAttribute('aria-activedescendant');
    }
  };

  const makeRow = (option: FontOption, optionsById: FontOption[], extraClass = ''): HTMLElement => {
    const row = document.createElement('div');
    row.id = `${uid}-opt-${optionsById.length}`;
    row.className = `hop-sl-popover-row ${extraClass}`.trim();
    row.setAttribute('role', 'option');
    row.dataset.value = option.value;
    row.setAttribute('aria-selected', String(!state.mixed && option.family === state.family && !option.theme));
    const name = document.createElement('span');
    name.className = 'hop-sl-popover-name';
    name.textContent = optionLabel(option);
    name.style.fontFamily = cssFamily(option.family);
    row.appendChild(name);
    if (option.theme) {
      const hint = document.createElement('span');
      hint.className = 'hop-sl-popover-hint';
      hint.textContent = option.family;
      row.appendChild(hint);
    }
    row.addEventListener('pointerdown', (e) => e.preventDefault());
    row.addEventListener('click', () => pick(option));
    optionsById.push(option);
    return row;
  };

  function render() {
    const query = search.value;
    const groups = filterFontGroups(allGroups, query);
    const custom = customFontOption(query, allGroups);
    const flat: FontOption[] = [];
    list.textContent = '';
    rows = [];
    if (custom) {
      const row = makeRow(custom, flat, 'is-custom');
      row.firstElementChild!.textContent = t('hop.slidePolish.useTyped', { name: custom.family });
      list.appendChild(row);
      rows.push(row);
    }
    for (const group of groups) {
      const section = document.createElement('div');
      section.setAttribute('role', 'group');
      const title = document.createElement('div');
      title.className = 'hop-sl-popover-group';
      title.id = `${uid}-g-${group.id}`;
      title.textContent = t(GROUP_LABEL[group.id]);
      section.setAttribute('aria-labelledby', title.id);
      section.appendChild(title);
      for (const option of group.options) {
        const row = makeRow(option, flat);
        section.appendChild(row);
        rows.push(row);
      }
      list.appendChild(section);
    }
    if (rows.length === 0) {
      const empty = document.createElement('div');
      empty.className = 'hop-sl-popover-empty';
      empty.textContent = t('hop.slidePolish.noMatch');
      list.appendChild(empty);
    }
    setCursor(query.trim() === '' ? rows.findIndex((r) => r.getAttribute('aria-selected') === 'true') : 0);
    if (query.trim() === '' && cursor >= 0) rows[cursor]?.scrollIntoView({ block: 'center' });
  }

  search.addEventListener('input', render);
  search.addEventListener('keydown', (e) => {
    if (e.isComposing) return;
    if (e.key === 'ArrowDown') { e.preventDefault(); setCursor(cursor + 1); }
    else if (e.key === 'ArrowUp') { e.preventDefault(); setCursor(cursor - 1); }
    else if (e.key === 'Home' && e.ctrlKey) { e.preventDefault(); setCursor(0); }
    else if (e.key === 'End' && e.ctrlKey) { e.preventDefault(); setCursor(rows.length - 1); }
    else if (e.key === 'Enter') {
      e.preventDefault();
      const row = rows[cursor];
      if (row) row.click();
    }
  });

  button.addEventListener('click', () => (popover.isOpen() ? popover.close() : popover.open()));
  button.addEventListener('keydown', (e) => {
    if (e.key === 'ArrowDown' && !state.disabled) {
      e.preventDefault();
      popover.open();
    }
  });

  return {
    element: wrap,
    button,
    setState(next) {
      state = next;
      const shown = next.mixed ? t('hop.slidePolish.mixedFamily') : next.family;
      label.textContent = shown;
      label.style.fontFamily = next.mixed || !next.family ? '' : cssFamily(next.family);
      button.disabled = next.disabled;
      button.setAttribute('aria-label', `${t('hop.slidePolish.fontFamily')}: ${shown}`);
      if (next.disabled) popover.close();
    },
    open: () => { if (!state.disabled) popover.open(); },
    close: () => popover.close(),
    isOpen: () => popover.isOpen(),
    destroy: () => popover.destroy(),
  };
}
