import { afterEach, describe, expect, it, vi } from 'vitest';
import { closeToolbarPopup, createToolbarPopup, observeStyleOverflowPortal } from './toolbar-popup';

function createFakeNode(tag = 'div') {
  const listeners = new Map<string, Set<(ev: Record<string, unknown>) => void>>();
  const classes = new Set<string>();
  const styleStore: Record<string, string> = {};
  const attrs: Record<string, string> = {};

  const node: Record<string, unknown> = {
    tagName: tag.toUpperCase(),
    id: '',
    hidden: false,
    disabled: false,
    parentNode: null as Record<string, unknown> | null,
    children: [] as Array<Record<string, unknown>>,
    get nextSibling() {
      const parent = node.parentNode as { children?: Array<Record<string, unknown>> } | null;
      if (!parent?.children) return null;
      const idx = parent.children.indexOf(node);
      return idx >= 0 && idx + 1 < parent.children.length ? parent.children[idx + 1] : null;
    },
    appendChild(child: Record<string, unknown>) {
      const prev = child.parentNode as { children?: Array<Record<string, unknown>> } | null;
      if (prev?.children) {
        const i = prev.children.indexOf(child);
        if (i >= 0) prev.children.splice(i, 1);
      }
      child.parentNode = node;
      (node.children as Array<Record<string, unknown>>).push(child);
      return child;
    },
    insertBefore(child: Record<string, unknown>, ref: Record<string, unknown> | null) {
      const prev = child.parentNode as { children?: Array<Record<string, unknown>> } | null;
      if (prev?.children) {
        const i = prev.children.indexOf(child);
        if (i >= 0) prev.children.splice(i, 1);
      }
      child.parentNode = node;
      const list = node.children as Array<Record<string, unknown>>;
      const idx = ref ? list.indexOf(ref) : -1;
      if (idx >= 0) list.splice(idx, 0, child);
      else list.push(child);
      return child;
    },
    contains(target: unknown): boolean {
      let cur = target as Record<string, unknown> | null;
      while (cur) {
        if (cur === node) return true;
        cur = (cur.parentNode as Record<string, unknown> | null) ?? null;
      }
      return false;
    },
    setAttribute(k: string, v: string) {
      attrs[k] = v;
    },
    getAttribute(k: string) {
      return attrs[k] ?? null;
    },
    focus: vi.fn(),
    querySelector(selector: string) {
      const match = (n: Record<string, unknown>): boolean => {
        if (selector.startsWith('#')) return n.id === selector.slice(1);
        if (selector.startsWith('.')) return (n.classList as { contains: (c: string) => boolean }).contains(selector.slice(1));
        return false;
      };
      for (const child of node.children as Array<Record<string, unknown>>) {
        if (match(child)) return child;
        const deep = (child.querySelector as (s: string) => Record<string, unknown> | null)(selector);
        if (deep) return deep;
      }
      return null;
    },
    classList: {
      add: (...names: string[]) => names.forEach((n) => classes.add(n)),
      remove: (...names: string[]) => names.forEach((n) => classes.delete(n)),
      contains: (name: string) => classes.has(name),
      toggle: (name: string, force?: boolean) => {
        if (force === undefined) {
          if (classes.has(name)) classes.delete(name);
          else classes.add(name);
        } else if (force) {
          classes.add(name);
        } else {
          classes.delete(name);
        }
      },
    },
    style: new Proxy(styleStore, {
      get(target, prop: string) {
        if (prop === 'setProperty') return (k: string, v: string) => { target[k] = v; };
        if (prop === 'removeProperty') return (k: string) => { delete target[k]; };
        return target[prop] ?? '';
      },
      set(target, prop: string, val: string) {
        target[prop] = val;
        return true;
      },
    }),
    addEventListener(type: string, fn: (ev: Record<string, unknown>) => void) {
      let set = listeners.get(type);
      if (!set) {
        set = new Set();
        listeners.set(type, set);
      }
      set.add(fn);
    },
    removeEventListener(type: string, fn: (ev: Record<string, unknown>) => void) {
      listeners.get(type)?.delete(fn);
    },
    dispatchEvent(ev: Record<string, unknown>) {
      listeners.get(String(ev.type))?.forEach((fn) => fn(ev));
      return true;
    },
  };
  return node;
}

function setupFakeDom(width = 412, height = 900) {
  const doc = createFakeNode('document');
  const body = createFakeNode('body');
  doc.body = body;
  doc.documentElement = { clientWidth: width, clientHeight: height };
  body.ownerDocument = doc;
  const win = createFakeNode('window');
  win.innerWidth = width;
  win.innerHeight = height;
  vi.stubGlobal('document', doc);
  vi.stubGlobal('window', win);
  vi.stubGlobal('Node', Object);
  return { doc, body, win };
}

function mockRect(rect: Partial<DOMRect>): DOMRect {
  return {
    x: rect.left ?? 0,
    y: rect.top ?? 0,
    left: rect.left ?? 0,
    top: rect.top ?? 0,
    right: rect.right ?? (rect.left ?? 0) + (rect.width ?? 0),
    bottom: rect.bottom ?? (rect.top ?? 0) + (rect.height ?? 0),
    width: rect.width ?? 0,
    height: rect.height ?? 0,
    toJSON: () => ({}),
  } as DOMRect;
}

describe('toolbar-popup', () => {
  afterEach(() => {
    closeToolbarPopup();
    vi.unstubAllGlobals();
    vi.restoreAllMocks();
  });

  it('portals panel to document.body and restores original parent/sibling on close', () => {
    const { doc, body } = setupFakeDom(412, 900);
    const toolbar = createFakeNode('div');
    const host = createFakeNode('div');
    const button = createFakeNode('button');
    const panel = createFakeNode('div');
    (panel.classList as { add: (n: string) => void }).add('custom-select-menu');
    const option = createFakeNode('button');
    (panel.appendChild as (c: unknown) => void)(option);
    const trailing = createFakeNode('span');

    (host.appendChild as (c: unknown) => void)(button);
    (host.appendChild as (c: unknown) => void)(panel);
    (host.appendChild as (c: unknown) => void)(trailing);
    (toolbar.appendChild as (c: unknown) => void)(host);
    (body.appendChild as (c: unknown) => void)(toolbar);

    button.getBoundingClientRect = () => mockRect({ left: 16, top: 80, bottom: 108, width: 120, height: 28 });
    panel.getBoundingClientRect = () => mockRect({ left: 16, top: 110, width: 220, height: 240 });

    const popup = createToolbarPopup(
      host as unknown as HTMLElement,
      button as unknown as HTMLButtonElement,
      panel as unknown as HTMLElement,
    );
    expect(panel.hidden).toBe(true);
    expect(panel.parentNode).toBe(host);

    popup.open();
    expect(panel.parentNode).toBe(body);
    expect((panel.classList as { contains: (c: string) => boolean }).contains('hop-portal-open')).toBe(true);
    expect((panel.style as Record<string, string>).position).toBe('fixed');
    expect((panel.style as Record<string, string>).top).toBe('110px');
    expect((panel.style as Record<string, string>).left).toBe('16px');
    expect((panel.style as Record<string, string>).minWidth).toBe('120px');

    (doc.dispatchEvent as (e: unknown) => void)({ type: 'mousedown', target: option });
    expect(panel.hidden).toBe(false);

    const outside = createFakeNode('div');
    (body.appendChild as (c: unknown) => void)(outside);
    (doc.dispatchEvent as (e: unknown) => void)({ type: 'mousedown', target: outside });
    expect(panel.hidden).toBe(true);
    expect(panel.parentNode).toBe(host);
    expect(panel.nextSibling).toBe(trailing);
    expect((panel.classList as { contains: (c: string) => boolean }).contains('hop-portal-open')).toBe(false);
  });

  it('flips upward when bottom viewport space is smaller than top space and closes on Escape', () => {
    const { doc, body } = setupFakeDom(412, 800);
    const host = createFakeNode('div');
    const button = createFakeNode('button');
    const panel = createFakeNode('div');
    (panel.classList as { add: (n: string) => void }).add('tb-split-menu');
    (host.appendChild as (c: unknown) => void)(button);
    (host.appendChild as (c: unknown) => void)(panel);
    (body.appendChild as (c: unknown) => void)(host);

    button.getBoundingClientRect = () => mockRect({ left: 320, top: 700, bottom: 728, width: 80, height: 28 });
    host.getBoundingClientRect = () => mockRect({ left: 300, top: 700, bottom: 728, width: 100, height: 28 });
    panel.getBoundingClientRect = () => mockRect({ width: 180, height: 200 });

    const popup = createToolbarPopup(
      host as unknown as HTMLElement,
      button as unknown as HTMLButtonElement,
      panel as unknown as HTMLElement,
    );
    popup.open();

    const style = panel.style as Record<string, string>;
    expect(Number.parseInt(style.top, 10)).toBeLessThan(700);
    expect(Number.parseInt(style.left, 10)).toBeLessThanOrEqual(412 - 180 - 8);

    (doc.dispatchEvent as (e: unknown) => void)({ type: 'keydown', key: 'Escape', stopPropagation: vi.fn() });
    expect(panel.hidden).toBe(true);
    expect(panel.parentNode).toBe(host);
    expect(button.focus).toHaveBeenCalledTimes(1);
  });

  it('skips portaling when button has no layout rect', () => {
    const { body } = setupFakeDom(412, 800);
    const host = createFakeNode('div');
    const button = createFakeNode('button');
    const panel = createFakeNode('div');
    (host.appendChild as (c: unknown) => void)(button);
    (host.appendChild as (c: unknown) => void)(panel);
    (body.appendChild as (c: unknown) => void)(host);

    button.getBoundingClientRect = () => mockRect({});
    const popup = createToolbarPopup(
      host as unknown as HTMLElement,
      button as unknown as HTMLButtonElement,
      panel as unknown as HTMLElement,
    );
    popup.open();

    expect(panel.hidden).toBe(false);
    expect(panel.parentNode).toBe(host);
  });

  it('portals .sb-overflow-host panel via observeStyleOverflowPortal without conflicting with nested popups', () => {
    const { body, win } = setupFakeDom(412, 800);
    const observerCallbacks: Array<() => void> = [];
    class FakeMutationObserver {
      constructor(cb: () => void) {
        observerCallbacks.push(cb);
      }
      observe() {}
      disconnect() {}
    }
    vi.stubGlobal('MutationObserver', FakeMutationObserver);

    const styleBar = createFakeNode('div');
    const host = createFakeNode('div');
    (host.classList as { add: (n: string) => void }).add('sb-overflow-host');
    const button = createFakeNode('button');
    button.id = 'btn-style-overflow';
    button.getBoundingClientRect = () => mockRect({ left: 340, top: 60, bottom: 88, width: 28, height: 28 });
    const panel = createFakeNode('div');
    (panel.classList as { add: (n: string) => void }).add('sb-overflow-panel');
    panel.hidden = true;
    panel.getBoundingClientRect = () => mockRect({ width: 240, height: 64 });

    (host.appendChild as (c: unknown) => void)(button);
    (host.appendChild as (c: unknown) => void)(panel);
    (styleBar.appendChild as (c: unknown) => void)(host);
    (body.appendChild as (c: unknown) => void)(styleBar);

    const stop = observeStyleOverflowPortal(styleBar as unknown as ParentNode);
    (host.classList as { add: (n: string) => void }).add('open');
    panel.hidden = false;
    observerCallbacks.forEach((cb) => cb());

    expect(panel.parentNode).toBe(body);
    expect((panel.classList as { contains: (c: string) => boolean }).contains('hop-portal-open')).toBe(true);

    // A tap on a portaled alignment button must not reach upstream's document-capture "outside" close.
    const alignButton = createFakeNode('button');
    (panel.appendChild as (c: unknown) => void)(alignButton);
    const inside = { type: 'pointerdown', target: alignButton, stopPropagation: vi.fn() };
    (win.dispatchEvent as (e: unknown) => void)(inside);
    expect(inside.stopPropagation).toHaveBeenCalledOnce();
    const outside = { type: 'pointerdown', target: styleBar, stopPropagation: vi.fn() };
    (win.dispatchEvent as (e: unknown) => void)(outside);
    expect(outside.stopPropagation).not.toHaveBeenCalled();

    panel.hidden = true;
    (host.classList as { remove: (n: string) => void }).remove('open');
    observerCallbacks.forEach((cb) => cb());
    expect(panel.parentNode).toBe(host);
    stop();
  });
});
