/**
 * Row list of the slide outline panel: one keyed `<textarea>` per outline row.
 *
 * IME / focus rules (this is the part that must never go wrong):
 *  - a row's element is created once per key and REUSED; `render` only reconciles order, level and labels;
 *  - the value of a textarea is only written when it differs from the row text AND the row is not composing;
 *  - moving nodes can drop focus in some engines: the focused row (and its selection) is restored after a render, and
 *    `isRendering()` lets the owner ignore the blur / focusout events that this produces.
 * The class contains no outline logic: keys, paste and input are forwarded to the owner (`slide-outline-editor.ts`).
 */
import { t } from '../../hop-i18n';
import type { CaretTarget, OutlineCaret } from '../model/outline-keys';
import type { OutlineRow } from '../pure';
import { createLazyAutosizer } from './slide-outline-autosize';

export interface OutlineRowsCallbacks {
  onInput(index: number, value: string): void;
  onKeyDown(index: number, e: KeyboardEvent): void;
  onPaste(index: number, e: ClipboardEvent): void;
  /** the row got the focus or was clicked */
  onActivate(index: number): void;
  onCompositionEnd(index: number): void;
}

export interface OutlineRowsView {
  element: HTMLElement;
  render(rows: readonly OutlineRow[], activeSlideId: string | null): void;
  /** only moves the "current slide" highlight (no reconcile) */
  setActiveSlide(rows: readonly OutlineRow[], activeSlideId: string | null): void;
  focusRow(index: number, caret: CaretTarget): void;
  /**
   * The deck gave rows new identities (key changed, content did not): keep their elements - and with them focus and a
   * running composition - instead of recreating them.
   */
  rekey(pairs: ReadonlyArray<readonly [string, string]>): void;
  /** index of the row that has the focus, -1 when none */
  focusedIndex(): number;
  isComposing(): boolean;
  isRendering(): boolean;
  readCaret(index: number): OutlineCaret | null;
  autosizeAll(): void;
  destroy(): void;
}

interface RowEntry {
  key: string;
  li: HTMLLIElement;
  input: HTMLTextAreaElement;
  num: HTMLSpanElement;
  composing: boolean;
}

const isTitle = (row: OutlineRow): boolean => row.kind === 'title' || row.level <= 0;

export function createOutlineRowsView(cb: OutlineRowsCallbacks): OutlineRowsView {
  const list = document.createElement('ul');
  list.className = 'hop-so-list';
  list.setAttribute('aria-label', t('hop.slideOutline.listLabel'));
  const entries = new Map<string, RowEntry>();
  let keys: string[] = [];
  let rendering = false;

  const indexOf = (key: string) => keys.indexOf(key);

  const sizer = createLazyAutosizer();

  const create = (row: OutlineRow): RowEntry => {
    const li = document.createElement('li');
    li.className = 'hop-so-row';
    const num = document.createElement('span');
    num.className = 'hop-so-num';
    num.setAttribute('aria-hidden', 'true');
    const input = document.createElement('textarea');
    input.className = 'hop-so-input';
    input.rows = 1;
    input.spellcheck = false;
    input.autocomplete = 'off';
    input.setAttribute('autocapitalize', 'off');
    input.enterKeyHint = 'enter';
    li.append(num, input);
    const entry: RowEntry = { key: row.key, li, input, num, composing: false };
    const idx = () => indexOf(entry.key);
    input.addEventListener('input', () => {
      sizer.now(input);
      cb.onInput(idx(), input.value);
    });
    input.addEventListener('keydown', (e) => cb.onKeyDown(idx(), e));
    input.addEventListener('paste', (e) => cb.onPaste(idx(), e));
    input.addEventListener('focus', () => { if (!rendering) cb.onActivate(idx()); });
    input.addEventListener('click', () => cb.onActivate(idx()));
    input.addEventListener('compositionstart', () => { entry.composing = true; });
    input.addEventListener('compositionend', () => {
      entry.composing = false;
      cb.onCompositionEnd(idx());
    });
    // a click on the number badge / padding of the row puts the caret in its field
    li.addEventListener('mousedown', (e) => {
      if (e.target === li || e.target === num) {
        e.preventDefault();
        input.focus();
      }
    });
    entries.set(entry.key, entry);
    return entry;
  };

  /** true when the text changed: the caller sizes every changed row in ONE batch after they are attached */
  const decorate = (entry: RowEntry, row: OutlineRow, slideNumber: number): boolean => {
    const title = isTitle(row);
    entry.li.dataset.kind = row.kind;
    entry.li.dataset.level = String(row.level);
    entry.li.classList.toggle('is-title', title);
    entry.input.setAttribute('aria-label', title
      ? t('hop.slideOutline.titleRowLabel', { n: slideNumber })
      : t('hop.slideOutline.bodyRowLabel', { n: slideNumber, level: row.level }));
    entry.input.placeholder = title ? t('hop.slideOutline.titlePlaceholder') : t('hop.slideOutline.bodyPlaceholder');
    entry.num.textContent = title ? String(slideNumber) : '';
    if (entry.input.value !== row.text && !entry.composing) {
      entry.input.value = row.text;
      return true;
    }
    return false;
  };

  const markActive = (rows: readonly OutlineRow[], activeSlideId: string | null) => {
    rows.forEach((row) => {
      const entry = entries.get(row.key);
      if (!entry) return;
      const inActive = activeSlideId !== null && row.slideId === activeSlideId;
      entry.li.classList.toggle('is-active-slide', inActive);
      if (isTitle(row)) entry.li.setAttribute('aria-current', inActive ? 'true' : 'false');
    });
  };

  const focusedEntryKey = (): string | null => {
    const active = document.activeElement;
    if (!active || !list.contains(active)) return null;
    for (const [key, entry] of entries) if (entry.input === active) return key;
    return null;
  };

  const caretTo = (input: HTMLTextAreaElement, caret: CaretTarget) => {
    if (caret === 'keep') return;
    const len = input.value.length;
    const pos = caret === 'start' ? 0 : caret === 'end' ? len : Math.max(0, Math.min(len, Math.trunc(caret)));
    input.setSelectionRange(pos, pos);
  };

  return {
    element: list,
    render(rows, activeSlideId) {
      const focusKey = focusedEntryKey();
      const focused = focusKey ? entries.get(focusKey) : undefined;
      const selection = focused ? [focused.input.selectionStart, focused.input.selectionEnd] as const : null;
      rendering = true;
      try {
        keys = rows.map((r) => r.key);
        const live = new Set(keys);
        for (const [key, entry] of entries) {
          if (live.has(key)) continue;
          entry.li.remove();
          sizer.forget(entry.input);
          entries.delete(key);
        }
        let slideNumber = 0;
        let cursor: ChildNode | null = list.firstChild;
        const resized: HTMLTextAreaElement[] = [];
        for (const row of rows) {
          if (isTitle(row)) slideNumber += 1;
          const entry = entries.get(row.key) ?? create(row);
          if (decorate(entry, row, Math.max(1, slideNumber))) resized.push(entry.input);
          if (entry.li === cursor) cursor = cursor.nextSibling;
          else list.insertBefore(entry.li, cursor);
        }
        sizer.request(resized);
        markActive(rows, activeSlideId);
        if (focused && document.activeElement !== focused.input && entries.has(focusKey as string)) {
          focused.input.focus({ preventScroll: true });
          if (selection && selection[0] !== null && selection[1] !== null) focused.input.setSelectionRange(selection[0], selection[1]);
        }
      } finally {
        rendering = false;
      }
    },
    setActiveSlide: markActive,
    rekey(pairs) {
      const moved: Array<[string, RowEntry]> = [];
      for (const [from, to] of pairs) {
        const entry = entries.get(from);
        if (entry && from !== to) moved.push([to, entry]);
      }
      for (const [, entry] of moved) entries.delete(entry.key);
      for (const [to, entry] of moved) {
        entry.key = to;
        entries.set(to, entry);
      }
      keys = keys.map((k) => pairs.find(([from]) => from === k)?.[1] ?? k);
    },
    focusRow(index, caret) {
      const entry = entries.get(keys[index]);
      if (!entry) return;
      entry.input.focus();
      caretTo(entry.input, caret);
      entry.li.scrollIntoView?.({ block: 'nearest' });
    },
    focusedIndex() {
      const key = focusedEntryKey();
      return key === null ? -1 : indexOf(key);
    },
    isComposing() {
      for (const entry of entries.values()) if (entry.composing) return true;
      return false;
    },
    isRendering: () => rendering,
    readCaret(index) {
      const entry = entries.get(keys[index]);
      if (!entry) return null;
      const { input } = entry;
      const style = getComputedStyle(input);
      const lineHeight = Number.parseFloat(style.lineHeight);
      const pad = (Number.parseFloat(style.paddingTop) || 0) + (Number.parseFloat(style.paddingBottom) || 0);
      const singleLine = Number.isFinite(lineHeight) && lineHeight > 0 && input.scrollHeight - pad <= lineHeight * 1.5;
      return { start: input.selectionStart ?? 0, end: input.selectionEnd ?? 0, length: input.value.length, singleLine };
    },
    autosizeAll() {
      sizer.request(Array.from(entries.values(), (entry) => entry.input));
    },
    destroy() {
      sizer.destroy();
      entries.clear();
      list.remove();
    },
  };
}
