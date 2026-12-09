import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { mountDocumentFormatMode, uiModeForFormat } from './document-format-mode';

interface FakeEventMap {
  [type: string]: Array<(ev?: unknown) => void>;
}

interface FakeEl {
  tagName: string;
  id: string;
  className: string;
  type: string;
  value: string;
  textContent: string;
  title: string;
  hidden: boolean;
  disabled: boolean;
  dataset: Record<string, string>;
  attrs: Record<string, string>;
  children: FakeEl[];
  options: FakeEl[];
  parentElement: FakeEl | null;
  listeners: FakeEventMap;
  classList: {
    contains(c: string): boolean;
    toggle(c: string, force?: boolean): void;
    add(c: string): void;
    remove(c: string): void;
  };
  setAttribute(k: string, v: string): void;
  getAttribute(k: string): string | null;
  appendChild(node: FakeEl): FakeEl;
  append(...nodes: FakeEl[]): void;
  insertBefore(node: FakeEl, ref: FakeEl | null): FakeEl;
  replaceChildren(...nodes: FakeEl[]): void;
  remove(): void;
  addEventListener(type: string, fn: (ev?: unknown) => void): void;
  dispatchEvent(ev: { type: string; preventDefault?: () => void }): void;
  querySelector(selector: string): FakeEl | null;
  querySelectorAll(selector: string): FakeEl[];
}

function makeFakeEl(tagName: string): FakeEl {
  const classes = new Set<string>();
  const syncClass = (el: FakeEl) => {
    el.className = [...classes].join(' ');
  };
  const el: FakeEl = {
    tagName: tagName.toUpperCase(),
    id: '',
    get className() {
      return [...classes].join(' ');
    },
    set className(val: string) {
      classes.clear();
      for (const token of val.split(/\s+/).filter(Boolean)) classes.add(token);
    },
    type: '',
    value: '',
    textContent: '',
    title: '',
    hidden: false,
    disabled: false,
    dataset: {},
    attrs: {},
    children: [],
    get options() {
      return el.children.filter((c) => c.tagName === 'OPTION');
    },
    parentElement: null,
    listeners: {},
    classList: {
      contains: (c) => classes.has(c),
      toggle: (c, force) => {
        if (force === undefined ? !classes.has(c) : force) classes.add(c);
        else classes.delete(c);
        syncClass(el);
      },
      add: (c) => {
        classes.add(c);
        syncClass(el);
      },
      remove: (c) => {
        classes.delete(c);
        syncClass(el);
      },
    },
    setAttribute(k, v) {
      el.attrs[k] = v;
      if (k.startsWith('data-')) {
        const camel = k.slice(5).replace(/-([a-z])/g, (_, ch: string) => ch.toUpperCase());
        el.dataset[camel] = v;
      }
    },
    getAttribute(k) {
      return el.attrs[k] ?? null;
    },
    appendChild(node) {
      node.parentElement = el;
      el.children.push(node);
      if (el.tagName === 'SELECT' && !el.value && node.tagName === 'OPTION') {
        el.value = node.value;
      }
      return node;
    },
    append(...nodes) {
      for (const n of nodes) el.appendChild(n);
    },
    insertBefore(node, ref) {
      node.parentElement = el;
      const idx = ref ? el.children.indexOf(ref) : -1;
      if (idx === -1) el.children.push(node);
      else el.children.splice(idx, 0, node);
      return node;
    },
    replaceChildren(...nodes) {
      el.children = [];
      for (const n of nodes) el.appendChild(n);
    },
    remove() {
      if (!el.parentElement) return;
      const idx = el.parentElement.children.indexOf(el);
      if (idx >= 0) el.parentElement.children.splice(idx, 1);
      el.parentElement = null;
    },
    addEventListener(type, fn) {
      (el.listeners[type] ??= []).push(fn);
    },
    dispatchEvent(ev) {
      for (const fn of el.listeners[ev.type] ?? []) fn(ev);
    },
    querySelector(selector) {
      return el.querySelectorAll(selector)[0] ?? null;
    },
    querySelectorAll(selector) {
      const results: FakeEl[] = [];
      const walk = (node: FakeEl) => {
        for (const child of node.children) {
          if (matchesSelector(child, selector)) results.push(child);
          walk(child);
        }
      };
      walk(el);
      return results;
    },
  };
  return el;
}

function matchesSelector(el: FakeEl, selector: string): boolean {
  for (const part of selector.split(',').map((s) => s.trim())) {
    if (!part) continue;
    if (part.startsWith('#') && el.id === part.slice(1)) return true;
    const dataAttr = /^\[data-([^=\]]+)="([^"]+)"\]$/.exec(part);
    if (dataAttr) {
      const key = dataAttr[1];
      const camel = key.replace(/-([a-z])/g, (_, ch: string) => ch.toUpperCase());
      if (el.getAttribute(`data-${key}`) === dataAttr[2] || el.dataset[camel] === dataAttr[2]) return true;
    }
    if (part.startsWith('.') && el.classList.contains(part.slice(1))) return true;
  }
  return false;
}

describe('document-format-mode & Word Ribbon UI switching', () => {
  const prevDocument = globalThis.document;

  beforeEach(() => {
    (globalThis as unknown as { document: { createElement(tag: string): FakeEl; getElementById(): null } }).document = {
      createElement: (tag: string) => makeFakeEl(tag),
      getElementById: () => null,
    };
  });

  afterEach(() => {
    (globalThis as unknown as { document: typeof prevDocument }).document = prevDocument;
  });

  it('maps hwp/hwpx to hancom UI mode and docx to word UI mode', () => {
    expect(uiModeForFormat('hwp')).toBe('hancom');
    expect(uiModeForFormat('hwpx')).toBe('hancom');
    expect(uiModeForFormat('docx')).toBe('word');
  });

  it('switches #studio-root data attributes, #sb-format-badge, and Word Ribbon interactions', () => {
    const studioRoot = makeFakeEl('div');
    const editorRow = makeFakeEl('div');
    editorRow.id = 'hop-editor-row';
    studioRoot.appendChild(editorRow);

    const statusBar = makeFakeEl('div');
    const sbPage = makeFakeEl('span');
    sbPage.id = 'sb-page';
    statusBar.appendChild(sbPage);

    const listeners = new Map<string, Array<(payload?: unknown) => void>>();
    const eventBus = {
      emit: vi.fn((event: string, payload?: unknown) => {
        for (const fn of listeners.get(event) ?? []) fn(payload);
      }),
      on: vi.fn((event: string, fn: (payload?: unknown) => void) => {
        const list = listeners.get(event) ?? [];
        list.push(fn);
        listeners.set(event, list);
      }),
      off: vi.fn(),
    };
    const dispatcher = { dispatch: vi.fn() };
    const setPageDef = vi.fn(() => ({ ok: true }));
    const wasm = {
      findOrCreateFontId: vi.fn(() => 4),
      getPageDef: vi.fn(() => ({ width: 59528, height: 84188, marginTop: 7200, marginBottom: 7200, marginLeft: 7200, marginRight: 7200, landscape: false })),
      setPageDef,
    };

    const controller = mountDocumentFormatMode({
      wasm,
      eventBus: eventBus as never,
      dispatcher: dispatcher as never,
      studioRoot: studioRoot as unknown as HTMLElement,
      statusBar: statusBar as unknown as HTMLElement,
      beforeEditorEl: editorRow as unknown as HTMLElement,
    });

    expect(studioRoot.dataset.docFormat).toBe('hwp');
    expect(studioRoot.dataset.uiMode).toBe('hancom');
    expect(studioRoot.children[0]).toBe(controller.ribbonElement);
    expect(statusBar.children[0]).toBe(controller.badgeElement);
    expect(controller.badgeElement?.textContent).toBe('한글 HWP');

    controller.setFormat('docx');
    controller.setEnabled(true);
    expect(studioRoot.dataset.docFormat).toBe('docx');
    expect(studioRoot.dataset.uiMode).toBe('word');
    expect(controller.badgeElement?.textContent).toBe('DOCX');
    expect(eventBus.emit).toHaveBeenCalledWith('document-format-changed', { format: 'docx', uiMode: 'word' });

    const ribbon = controller.ribbonElement as unknown as FakeEl;
    const layoutTab = ribbon.querySelector('[data-ribbon-tab="layout"]')!;
    layoutTab.dispatchEvent({ type: 'click', preventDefault() {} });
    expect(controller.getActiveWordTab()).toBe('layout');
    expect(ribbon.querySelector('[data-ribbon-panel="layout"]')!.hidden).toBe(false);
    expect(ribbon.querySelector('[data-ribbon-panel="home"]')!.hidden).toBe(true);

    const narrowMarginBtn = ribbon.querySelector('[data-word-margin="narrow"]')!;
    narrowMarginBtn.dispatchEvent({ type: 'click', preventDefault() {} });
    // Margin presets run through the shared `page:margin-*` command (host/wordcraft/style-presets.ts),
    // which the Hangul toolbar also uses; the payload itself is covered by style-presets*.test.ts.
    expect(dispatcher.dispatch).toHaveBeenCalledWith('page:margin-narrow', expect.any(Object));
    expect(setPageDef).not.toHaveBeenCalled();

    const homeTab = ribbon.querySelector('[data-ribbon-tab="home"]')!;
    homeTab.dispatchEvent({ type: 'click', preventDefault() {} });
    ribbon.querySelector('[data-word-style="h1"]')!.dispatchEvent({ type: 'click', preventDefault() {} });
    expect(dispatcher.dispatch).toHaveBeenCalledWith('format:style-h1', expect.any(Object));

    const fontSelect = ribbon.querySelector('.hop-wr-font-select')!;
    fontSelect.value = 'Calibri';
    fontSelect.dispatchEvent({ type: 'change' });
    expect(wasm.findOrCreateFontId).toHaveBeenCalledWith('Calibri');

    const sizeSelect = ribbon.querySelector('.hop-wr-size-select')!;
    sizeSelect.value = '16';
    sizeSelect.dispatchEvent({ type: 'change' });
    expect(eventBus.emit).toHaveBeenCalledWith('format-char', { fontSize: 1600 });

    const lsSelect = ribbon.querySelector('.hop-wr-ls-select')!;
    lsSelect.value = '150';
    lsSelect.dispatchEvent({ type: 'change' });
    expect(dispatcher.dispatch).toHaveBeenCalledWith('format:line-spacing', { value: 150 });

    ribbon.querySelector('[data-cmd="format:align-center"]')!.dispatchEvent({ type: 'click', preventDefault() {} });
    ribbon.querySelector('[data-cmd="file:save"]')!.dispatchEvent({ type: 'click', preventDefault() {} });
    ribbon.querySelector('[data-cmd="file:save-as-hwp"]')!.dispatchEvent({ type: 'click', preventDefault() {} });
    expect(dispatcher.dispatch).toHaveBeenCalledWith('format:align-center', expect.any(Object));
    expect(dispatcher.dispatch).toHaveBeenCalledWith('file:save', expect.any(Object));
    expect(dispatcher.dispatch).toHaveBeenCalledWith('file:save-as-hwp', expect.any(Object));

    controller.setFormat('hwpx');
    expect(studioRoot.dataset.uiMode).toBe('hancom');
    expect(controller.badgeElement?.textContent).toBe('한글 HWPX');
  });
});
