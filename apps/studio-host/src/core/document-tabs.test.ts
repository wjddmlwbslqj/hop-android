import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { DocumentInfo, EventBus } from '@/upstream/core';
import { DocumentTabManager, type DocumentTabHost } from './document-tabs';

class FakeElement {
  id = '';
  className = '';
  textContent = '';
  title = '';
  type = '';
  parent: FakeElement | null = null;
  children: FakeElement[] = [];
  attributes = new Map<string, string>();
  private listeners = new Map<string, Array<(event: { stopPropagation(): void }) => void>>();

  constructor(readonly tagName: string) {}

  setAttribute(name: string, value: string): void {
    this.attributes.set(name, value);
  }

  getAttribute(name: string): string | undefined {
    return this.attributes.get(name);
  }

  append(...nodes: FakeElement[]): void {
    for (const node of nodes) {
      node.parent = this;
      this.children.push(node);
    }
  }

  appendChild(child: FakeElement): FakeElement {
    this.append(child);
    return child;
  }

  replaceChildren(...nodes: FakeElement[]): void {
    this.children = [];
    this.append(...nodes);
  }

  insertBefore(node: FakeElement, referenceNode: FakeElement | null): FakeElement {
    node.parent = this;
    const index = referenceNode ? this.children.indexOf(referenceNode) : -1;
    if (index === -1) {
      this.children.push(node);
    } else {
      this.children.splice(index, 0, node);
    }
    return node;
  }

  addEventListener(type: string, listener: (event: { stopPropagation(): void }) => void): void {
    const existing = this.listeners.get(type) ?? [];
    existing.push(listener);
    this.listeners.set(type, existing);
  }

  click(): void {
    let stopped = false;
    const event = {
      stopPropagation: () => {
        stopped = true;
      },
    };
    let current: FakeElement | null = this;
    while (current && !stopped) {
      for (const listener of current.listeners.get('click') ?? []) {
        listener(event);
      }
      current = current.parent;
    }
  }
}

class FakeDocument {
  createElement(tagName: string): FakeElement {
    return new FakeElement(tagName);
  }
}

function docInfo(pageCount = 1): DocumentInfo {
  return { pageCount } as DocumentInfo;
}

describe('DocumentTabManager', () => {
  beforeEach(() => {
    (globalThis as { document?: Document }).document = new FakeDocument() as unknown as Document;
  });

  afterEach(() => {
    delete (globalThis as { document?: Document }).document;
  });

  function createHarness(overrides: Partial<DocumentTabHost> = {}) {
    const eventBus = { emit: vi.fn() } as unknown as EventBus;
    const host: DocumentTabHost = {
      exportHwpBytes: vi.fn(() => new Uint8Array([9, 9])),
      restoreTabDocument: vi.fn(async () => {}),
      createBlankTabDocument: vi.fn(async () => ({
        title: '문서',
        docId: null,
        bytes: new Uint8Array([1]),
        docInfo: docInfo(1),
      })),
      openFileInNewTab: vi.fn(async () => {}),
      onAllTabsClosed: vi.fn(async () => {}),
      ...overrides,
    };
    const manager = new DocumentTabManager(eventBus, host);
    const root = new FakeElement('div');
    const toolbar = new FakeElement('div');
    toolbar.id = 'icon-toolbar';
    root.append(toolbar);
    manager.mount(root as unknown as HTMLElement, toolbar as unknown as HTMLElement);
    return { manager, host, eventBus, root, toolbar };
  }

  it('mounts the tab bar before the reference element with add and open buttons', () => {
    const { root, toolbar } = createHarness();
    expect(root.children).toHaveLength(2);
    const bar = root.children[0];
    expect(bar.id).toBe('hop-doc-tabs');
    expect(bar.getAttribute('role')).toBe('tablist');
    expect(root.children[1]).toBe(toolbar);
    expect(bar.children.map((el) => el.className)).toEqual(['hop-doc-tab-add', 'hop-doc-tab-open']);
    expect(bar.children[0].textContent).toBe('+');
    expect(bar.children[1].textContent).toBe('📂');
  });

  it('upserts tabs, deduplicates by sourcePath, and preserves prior tab bytes', () => {
    const exportHwpBytes = vi.fn(() => new Uint8Array([99, 99]));
    const { manager } = createHarness({ exportHwpBytes });

    const first = manager.upsertActiveDocument({
      docId: 'doc-1',
      title: 'first.hwp',
      sourcePath: '/docs/first.hwp',
      format: 'hwp',
      dirty: false,
      bytes: new Uint8Array([1, 2]),
      docInfo: docInfo(1),
    });

    const second = manager.upsertActiveDocument({
      docId: 'doc-2',
      title: 'second.hwp',
      sourcePath: '/docs/second.hwp',
      format: 'hwpx',
      dirty: false,
      bytes: new Uint8Array([3, 4]),
      docInfo: docInfo(2),
    });

    expect(exportHwpBytes).not.toHaveBeenCalled();
    expect(Array.from(first.bytes!)).toEqual([1, 2]);
    expect(manager.getTabs()).toHaveLength(2);
    expect(manager.getActiveTab()?.id).toBe(second.id);

    const updatedFirst = manager.upsertActiveDocument({
      docId: 'doc-1',
      title: 'first-renamed.hwp',
      sourcePath: '/docs/first.hwp',
      format: 'hwp',
      dirty: true,
      bytes: new Uint8Array([5, 6]),
      docInfo: docInfo(3),
    });

    expect(updatedFirst.id).toBe(first.id);
    expect(manager.getTabs()).toHaveLength(2);
    expect(manager.getActiveTab()?.title).toBe('first-renamed.hwp');
    expect(Array.from(manager.getActiveTab()!.bytes!)).toEqual([5, 6]);
  });

  it('snapshots current tab before creating a new tab and tracks switching state', async () => {
    let activeBytes = new Uint8Array([10, 20]);
    let switchingDuringCreate = false;
    let managerRef: DocumentTabManager;
    const { manager, host } = createHarness({
      exportHwpBytes: () => activeBytes,
      createBlankTabDocument: async () => {
        switchingDuringCreate = managerRef.isSwitching();
        return {
          title: '새 문서',
          docId: null,
          bytes: new Uint8Array([30, 40]),
          docInfo: docInfo(1),
        };
      },
    });
    managerRef = manager;

    await manager.createNewTab();
    expect(manager.getTabs()).toHaveLength(1);
    expect(manager.isSwitching()).toBe(false);

    activeBytes = new Uint8Array([77, 88]);
    manager.syncActiveMetadata({ dirty: true });
    await manager.createNewTab();

    expect(switchingDuringCreate).toBe(true);
    expect(manager.isSwitching()).toBe(false);
    expect(manager.getTabs()).toHaveLength(2);
    expect(Array.from(manager.getTabs()[0].bytes!)).toEqual([77, 88]);
    expect(Array.from(manager.getActiveTab()!.bytes!)).toEqual([30, 40]);
    expect(host.restoreTabDocument).not.toHaveBeenCalled();
  });

  it('activates another tab, snapshots current bytes, emits tab-activated, and blocks re-entry', async () => {
    let resolveRestore!: () => void;
    let switchingDuringRestore = false;
    let managerRef: DocumentTabManager;
    const restoreTabDocument = vi.fn(
      () =>
        new Promise<void>((resolve) => {
          switchingDuringRestore = managerRef.isSwitching();
          resolveRestore = resolve;
        }),
    );
    const currentExport = vi.fn(() => new Uint8Array([55, 66]));
    const { manager, eventBus } = createHarness({
      exportHwpBytes: currentExport,
      restoreTabDocument,
    });
    managerRef = manager;

    const tab1 = manager.upsertActiveDocument({
      docId: null,
      title: 'one.hwp',
      sourcePath: null,
      format: 'hwp',
      dirty: false,
      bytes: new Uint8Array([1]),
      docInfo: docInfo(1),
    });
    const tab2 = manager.upsertActiveDocument({
      docId: null,
      title: 'two.hwp',
      sourcePath: null,
      format: 'hwp',
      dirty: false,
      bytes: null,
      docInfo: docInfo(2),
    });

    const activation = manager.activateTab(tab1.id);
    expect(manager.isSwitching()).toBe(true);
    await manager.activateTab(tab2.id);
    expect(restoreTabDocument).toHaveBeenCalledTimes(1);

    resolveRestore();
    await activation;

    expect(switchingDuringRestore).toBe(true);
    expect(manager.isSwitching()).toBe(false);
    expect(Array.from(tab2.bytes!)).toEqual([55, 66]);
    expect(manager.getActiveTab()?.id).toBe(tab1.id);
    expect(eventBus.emit).toHaveBeenCalledWith('tab-activated', tab1);
  });

  it('closes inactive, active, and final tabs appropriately without bubbling close clicks', async () => {
    const restoreTabDocument = vi.fn(async () => {});
    const onAllTabsClosed = vi.fn(async () => {});
    const exportHwpBytes = vi.fn(() => new Uint8Array([99]));
    const { manager, root } = createHarness({
      restoreTabDocument,
      onAllTabsClosed,
      exportHwpBytes,
    });

    const t1 = manager.upsertActiveDocument({
      docId: null,
      title: 'a.hwp',
      sourcePath: null,
      format: 'hwp',
      dirty: false,
      bytes: new Uint8Array([1]),
      docInfo: docInfo(1),
    });
    const t2 = manager.upsertActiveDocument({
      docId: null,
      title: 'b.hwp',
      sourcePath: null,
      format: 'hwp',
      dirty: false,
      bytes: new Uint8Array([2]),
      docInfo: docInfo(1),
    });
    const t3 = manager.upsertActiveDocument({
      docId: null,
      title: 'c.hwp',
      sourcePath: null,
      format: 'hwp',
      dirty: false,
      bytes: new Uint8Array([3]),
      docInfo: docInfo(1),
    });

    const bar = root.children[0];
    const firstCloseBtn = bar.children[0].children[1];
    firstCloseBtn.click();
    await Promise.resolve();

    expect(manager.getTabs().map((t) => t.id)).toEqual([t2.id, t3.id]);
    expect(manager.getActiveTab()?.id).toBe(t3.id);
    expect(restoreTabDocument).not.toHaveBeenCalled();

    exportHwpBytes.mockClear();
    await manager.closeTab(t3.id);
    expect(exportHwpBytes).not.toHaveBeenCalled();
    expect(manager.getActiveTab()?.id).toBe(t2.id);
    expect(restoreTabDocument).toHaveBeenCalledWith(t2);

    await manager.closeTab(t2.id);
    expect(manager.getTabs()).toHaveLength(0);
    expect(manager.getActiveTab()).toBeNull();
    expect(onAllTabsClosed).toHaveBeenCalledOnce();
  });

  it('updates title and dirty marker on syncActiveMetadata and snapshots before open click', () => {
    const exportHwpBytes = vi.fn(() => new Uint8Array([88, 77]));
    const openFileInNewTab = vi.fn(async () => {});
    const { manager, root } = createHarness({ exportHwpBytes, openFileInNewTab });

    const tab = manager.upsertActiveDocument({
      docId: 'doc-draft',
      title: 'draft.hwp',
      sourcePath: null,
      format: 'hwp',
      dirty: false,
      bytes: new Uint8Array([1]),
      docInfo: docInfo(1),
    });

    manager.syncActiveMetadata({ dirty: true, title: 'renamed.hwp', sourcePath: '/tmp/renamed.hwp' });

    const bar = root.children[0];
    const titleSpan = bar.children[0].children[0];
    expect(titleSpan.textContent).toBe('• renamed.hwp');
    expect(bar.children[0].title).toBe('/tmp/renamed.hwp');

    const openBtn = bar.children[bar.children.length - 1];
    openBtn.click();

    expect(exportHwpBytes).toHaveBeenCalledOnce();
    expect(Array.from(tab.bytes!)).toEqual([88, 77]);
    expect(openFileInNewTab).toHaveBeenCalledOnce();
  });

  it('skips export for clean snapshotted tabs and exports dirty or uninitialized tabs on switch', async () => {
    const exportHwpBytes = vi.fn(() => new Uint8Array([42, 43]));
    const { manager } = createHarness({ exportHwpBytes });

    const cachedTab = manager.upsertActiveDocument({
      docId: 'doc-cached',
      title: 'cached.hwp',
      sourcePath: '/docs/cached.hwp',
      format: 'hwp',
      dirty: false,
      bytes: new Uint8Array([1, 2]),
      docInfo: docInfo(1),
    });
    const lazyTab = manager.upsertActiveDocument({
      docId: 'doc-lazy',
      title: 'lazy.hwp',
      sourcePath: '/docs/lazy.hwp',
      format: 'hwp',
      dirty: false,
      bytes: null,
      docInfo: docInfo(1),
    });

    await manager.activateTab(cachedTab.id);
    expect(exportHwpBytes).toHaveBeenCalledTimes(1);
    expect(Array.from(lazyTab.bytes!)).toEqual([42, 43]);

    exportHwpBytes.mockClear();
    await manager.activateTab(lazyTab.id);
    expect(exportHwpBytes).not.toHaveBeenCalled();

    manager.syncActiveMetadata({ dirty: true });
    await manager.activateTab(cachedTab.id);
    expect(exportHwpBytes).toHaveBeenCalledTimes(1);
  });

  describe('closing a dirty tab (jr-02)', () => {
    function entry(title: string, dirty: boolean) {
      return { docId: null, title, sourcePath: `/d/${title}`, format: 'docx' as const, dirty, bytes: new Uint8Array([1]), docInfo: docInfo() };
    }

    it('keeps the tab when the user cancels the unsaved-changes dialog', async () => {
      const confirmCloseDirtyTab = vi.fn(async () => false);
      const { manager, host } = createHarness({ confirmCloseDirtyTab });
      const tab = manager.upsertActiveDocument(entry('a.docx', true));
      await manager.closeTab(tab.id);
      expect(confirmCloseDirtyTab).toHaveBeenCalledTimes(1);
      expect(manager.getTabs()).toHaveLength(1);
      expect(host.onAllTabsClosed).not.toHaveBeenCalled();
    });

    it('closes after confirmation and activates a dirty background tab before asking', async () => {
      const order: string[] = [];
      const restoreTabDocument = vi.fn(async (t: { title: string }) => { order.push(`restore:${t.title}`); });
      const confirmCloseDirtyTab = vi.fn(async (t: { title: string }) => { order.push(`confirm:${t.title}`); return true; });
      const { manager } = createHarness({ confirmCloseDirtyTab, restoreTabDocument });
      const dirty = manager.upsertActiveDocument(entry('dirty.docx', true));
      manager.upsertActiveDocument(entry('clean.docx', false));
      await manager.closeTab(dirty.id);
      expect(order).toEqual(['restore:dirty.docx', 'confirm:dirty.docx', 'restore:clean.docx']);
      expect(manager.getTabs().map((t) => t.title)).toEqual(['clean.docx']);
    });

    it('does not ask for clean tabs', async () => {
      const confirmCloseDirtyTab = vi.fn(async () => false);
      const { manager } = createHarness({ confirmCloseDirtyTab });
      const tab = manager.upsertActiveDocument(entry('c.docx', false));
      await manager.closeTab(tab.id);
      expect(confirmCloseDirtyTab).not.toHaveBeenCalled();
      expect(manager.getTabs()).toHaveLength(0);
    });
  });
});

import { afterEach as afterEachDocxTab, beforeEach as beforeEachDocxTab, describe as describeDocxTab, expect as expectDocxTab, it as itDocxTab, vi as viDocxTab } from 'vitest';
import { DocumentTabManager as DocxTabManager } from './document-tabs';
import type { DocumentFormat as DocxTabFormat } from './document-files';

interface TabFakeEl {
  tagName: string;
  id: string;
  className: string;
  type: string;
  title: string;
  textContent: string;
  attrs: Record<string, string>;
  children: TabFakeEl[];
  setAttribute(k: string, v: string): void;
  getAttribute(k: string): string | null;
  insertBefore(node: TabFakeEl, ref: TabFakeEl | null): TabFakeEl;
  appendChild(node: TabFakeEl): TabFakeEl;
  replaceChildren(...nodes: TabFakeEl[]): void;
  append(...nodes: TabFakeEl[]): void;
  addEventListener(type: string, fn: (event?: unknown) => void): void;
}

function makeTabFakeEl(tagName: string): TabFakeEl {
  const el: TabFakeEl = {
    tagName,
    id: '',
    className: '',
    type: '',
    title: '',
    textContent: '',
    attrs: {},
    children: [],
    setAttribute(k, v) {
      el.attrs[k] = v;
    },
    getAttribute(k) {
      return el.attrs[k] ?? null;
    },
    insertBefore(node, ref) {
      const idx = ref ? el.children.indexOf(ref) : -1;
      if (idx === -1) el.children.push(node);
      else el.children.splice(idx, 0, node);
      return node;
    },
    appendChild(node) {
      el.children.push(node);
      return node;
    },
    replaceChildren(...nodes) {
      el.children = [...nodes];
    },
    append(...nodes) {
      el.children.push(...nodes);
    },
    addEventListener() {},
  };
  return el;
}

describeDocxTab('DocumentTabManager DOCX badge & format preservation', () => {
  const prevDocument = globalThis.document;

  beforeEachDocxTab(() => {
    (globalThis as unknown as { document: { createElement(tag: string): TabFakeEl } }).document = {
      createElement: (tag: string) => makeTabFakeEl(tag),
    };
  });

  afterEachDocxTab(() => {
    (globalThis as unknown as { document: typeof prevDocument }).document = prevDocument;
  });

  itDocxTab('renders .hop-doc-tab-badge with data-format="docx" and creates new docx tabs via createNewTab("docx")', async () => {
    const info = {
      version: '5.0',
      pageCount: 1,
      sectionCount: 1,
      encrypted: false,
      fallbackFont: '맑은 고딕',
      fontsUsed: [],
    };
    const createBlankTabDocument = viDocxTab.fn(async (format?: DocxTabFormat) => ({
      title: format === 'docx' ? '제목 없음.docx' : '새 문서.hwp',
      docId: null,
      format: format ?? 'hwp',
      bytes: new Uint8Array([1, 2, 3]),
      docInfo: info,
    }));
    const eventBus = { emit: viDocxTab.fn(), on: viDocxTab.fn(), off: viDocxTab.fn() } as never;
    const manager = new DocxTabManager(eventBus, {
      exportHwpBytes: () => new Uint8Array([1, 2, 3]),
      restoreTabDocument: viDocxTab.fn(async () => {}),
      createBlankTabDocument,
      openFileInNewTab: viDocxTab.fn(async () => {}),
      onAllTabsClosed: viDocxTab.fn(async () => {}),
    });

    const parent = makeTabFakeEl('div');
    manager.mount(parent as unknown as HTMLElement, null);
    await manager.createNewTab('docx');

    expectDocxTab(createBlankTabDocument).toHaveBeenCalledWith('docx');
    expectDocxTab(manager.getActiveTab()?.format).toBe('docx');

    const bar = parent.children[0];
    const tabItem = bar.children[0];
    expectDocxTab(tabItem.getAttribute('data-format')).toBe('docx');
    const badge = tabItem.children[2];
    expectDocxTab(badge.className).toBe('hop-doc-tab-badge');
    expectDocxTab(badge.getAttribute('data-format')).toBe('docx');
    expectDocxTab(badge.textContent).toBe('DOCX');
  });
});
