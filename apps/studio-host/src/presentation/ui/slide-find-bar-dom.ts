import { t } from '../../hop-i18n';
import type { FindScope } from '../pure';

export type FindToggleKey = 'matchCase' | 'wholeWord' | 'includeNotes';
const TOGGLES: ReadonlyArray<readonly [FindToggleKey, string]> = [
  ['matchCase', 'hop.slideFind.matchCase'],
  ['wholeWord', 'hop.slideFind.wholeWord'],
  ['includeNotes', 'hop.slideFind.includeNotes'],
];
const SCOPES: ReadonlyArray<readonly [FindScope, string]> = [
  ['all', 'hop.slideFind.scopeAll'],
  ['slide', 'hop.slideFind.scopeSlide'],
  ['selection', 'hop.slideFind.scopeSelection'],
];

export interface SlideFindBarDom {
  element: HTMLDivElement;
  toggleReplace: HTMLButtonElement;
  findInput: HTMLInputElement;
  replaceInput: HTMLInputElement;
  replaceRow: HTMLDivElement;
  counter: HTMLSpanElement;
  where: HTMLDivElement;
  prev: HTMLButtonElement;
  next: HTMLButtonElement;
  close: HTMLButtonElement;
  replace: HTMLButtonElement;
  replaceAll: HTMLButtonElement;
  toggles: Record<FindToggleKey, HTMLButtonElement>;
  scopes: Record<FindScope, HTMLButtonElement>;
}

function button(className: string, text: string, label: string): HTMLButtonElement {
  const b = document.createElement('button');
  b.type = 'button';
  b.className = className;
  b.textContent = text;
  b.title = label;
  b.setAttribute('aria-label', label);
  // keep the caret in the input: pressing a bar button must not steal the focus first
  b.addEventListener('mousedown', (e) => e.preventDefault());
  return b;
}

function field(className: string, label: string): HTMLInputElement {
  const el = document.createElement('input');
  el.type = 'text';
  el.className = className;
  el.placeholder = label;
  el.setAttribute('aria-label', label);
  el.autocomplete = 'off';
  el.spellcheck = false;
  el.enterKeyHint = 'search';
  return el;
}

function row(className: string, ...children: HTMLElement[]): HTMLDivElement {
  const el = document.createElement('div');
  el.className = className;
  el.append(...children);
  return el;
}

function buildScopeGroup(): { scopeGroup: HTMLElement; scopes: Record<FindScope, HTMLButtonElement> } {
  const scopes = {} as Record<FindScope, HTMLButtonElement>;
  const scopeGroup = row('hop-sf-scopes');
  scopeGroup.setAttribute('role', 'radiogroup');
  scopeGroup.setAttribute('aria-label', t('hop.slideFind.scopeLabel'));
  for (const [key, label] of SCOPES) {
    const b = button('hop-sf-chip hop-sf-scope', t(label), t(label));
    b.dataset.findScope = key;
    b.setAttribute('role', 'radio');
    scopes[key] = b;
    scopeGroup.appendChild(b);
  }
  return { scopeGroup, scopes };
}

function buildToggles(): Record<FindToggleKey, HTMLButtonElement> {
  const toggles = {} as Record<FindToggleKey, HTMLButtonElement>;
  for (const [key, label] of TOGGLES) {
    const b = button('hop-sf-chip', t(label), t(label));
    b.dataset.findOption = key;
    b.setAttribute('aria-pressed', 'false');
    toggles[key] = b;
  }
  return toggles;
}

/** Static DOM of the slide find bar; all behaviour lives in `slide-find-bar.ts`. */
export function buildSlideFindBarDom(): SlideFindBarDom {
  const toggleReplace = button('hop-sf-toggle', '▸', t('hop.slideFind.toggleReplace'));
  toggleReplace.setAttribute('aria-expanded', 'false');
  const findInput = field('hop-sf-input hop-sf-find-input', t('hop.slideFind.findPlaceholder'));
  const counter = document.createElement('span');
  counter.className = 'hop-sf-counter';
  counter.setAttribute('aria-live', 'polite');
  const prev = button('hop-sf-btn hop-sf-prev', '↑', t('hop.slideFind.prev'));
  const next = button('hop-sf-btn hop-sf-next', '↓', t('hop.slideFind.next'));
  const close = button('hop-sf-btn hop-sf-close', '×', t('hop.slideFind.close'));
  const replaceInput = field('hop-sf-input hop-sf-replace-input', t('hop.slideFind.replacePlaceholder'));
  const replace = button('hop-sf-btn hop-sf-replace', t('hop.slideFind.replace'), t('hop.slideFind.replace'));
  const replaceAll = button('hop-sf-btn hop-sf-replace-all', t('hop.slideFind.replaceAll'), t('hop.slideFind.replaceAll'));
  const replaceRow = row('hop-sf-row hop-sf-replace-row', replaceInput, replace, replaceAll);
  replaceRow.hidden = true;

  const { scopeGroup, scopes } = buildScopeGroup();
  const toggles = buildToggles();
  const where = document.createElement('div');
  where.className = 'hop-sf-where';
  where.setAttribute('aria-live', 'polite');

  const element = document.createElement('div');
  element.className = 'hop-sf-bar';
  element.hidden = true;
  element.setAttribute('role', 'search');
  element.setAttribute('aria-label', t('hop.slideFind.title'));
  element.append(
    row('hop-sf-row hop-sf-main', toggleReplace, findInput, counter, prev, next, close),
    replaceRow,
    row('hop-sf-opts', scopeGroup, ...Object.values(toggles)),
    where,
  );
  return { element, toggleReplace, findInput, replaceInput, replaceRow, counter, where, prev, next, close, replace, replaceAll, toggles, scopes };
}
