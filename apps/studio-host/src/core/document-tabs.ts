import type { DocumentInfo, EventBus } from '@/upstream/core';
import { t } from '../hop-i18n';
import type { DocumentFormat } from './document-files';

export interface DocumentTabEntry {
  id: string;
  docId: string | null;
  title: string;
  sourcePath: string | null;
  format: DocumentFormat;
  dirty: boolean;
  bytes: Uint8Array | null;
  docInfo: DocumentInfo;
}

export interface DocumentTabHost {
  exportHwpBytes(): Uint8Array;
  restoreTabDocument(tab: DocumentTabEntry): Promise<void>;
  createBlankTabDocument(format?: DocumentFormat): Promise<{
    title: string;
    docId?: string | null;
    format?: DocumentFormat;
    bytes: Uint8Array | null;
    docInfo: DocumentInfo;
  } | null>;
  openFileInNewTab(): Promise<void>;
  onAllTabsClosed(): Promise<void>;
  /**
   * Called with the tab already active when it has unsaved changes.
   * Resolves false when the user cancels (save / don't save / cancel dialog).
   */
  confirmCloseDirtyTab?(tab: DocumentTabEntry): Promise<boolean>;
}

export class DocumentTabManager {
  private tabs: DocumentTabEntry[] = [];
  private activeTabId: string | null = null;
  private barEl: HTMLElement | null = null;
  private switching = false;
  private closing = false;

  constructor(
    private eventBus: EventBus,
    private host: DocumentTabHost,
  ) {}

  mount(parentEl: HTMLElement, beforeEl: HTMLElement | null): void {
    const bar = document.createElement('div');
    bar.id = 'hop-doc-tabs';
    bar.setAttribute('role', 'tablist');
    parentEl.insertBefore(bar, beforeEl);
    this.barEl = bar;
    this.render();
  }

  getTabs(): readonly DocumentTabEntry[] {
    return this.tabs;
  }

  getActiveTab(): DocumentTabEntry | null {
    return this.tabs.find((tab) => tab.id === this.activeTabId) ?? null;
  }

  isSwitching(): boolean {
    return this.switching;
  }

  snapshotActiveTab(): void {
    this.snapshotCurrentTabBytes();
  }

  syncActiveMetadata(
    meta: Partial<Pick<DocumentTabEntry, 'docId' | 'title' | 'sourcePath' | 'format' | 'dirty'>>,
  ): void {
    const active = this.getActiveTab();
    if (!active) return;
    if (meta.docId !== undefined) active.docId = meta.docId;
    if (meta.title !== undefined) active.title = meta.title;
    if (meta.sourcePath !== undefined) active.sourcePath = meta.sourcePath;
    if (meta.format !== undefined) active.format = meta.format;
    if (meta.dirty !== undefined) active.dirty = meta.dirty;
    this.render();
  }

  upsertActiveDocument(entry: Omit<DocumentTabEntry, 'id'>): DocumentTabEntry {
    if (entry.sourcePath) {
      const existing = this.tabs.find((tab) => tab.sourcePath === entry.sourcePath);
      if (existing) {
        existing.docId = entry.docId;
        existing.title = entry.title;
        existing.format = entry.format;
        existing.dirty = entry.dirty;
        existing.bytes = entry.bytes;
        existing.docInfo = entry.docInfo;
        this.activeTabId = existing.id;
        this.render();
        return existing;
      }
    }
    const created: DocumentTabEntry = {
      ...entry,
      id: `tab-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
    };
    this.tabs.push(created);
    this.activeTabId = created.id;
    this.render();
    return created;
  }

  async activateTab(tabId: string): Promise<void> {
    if (this.switching || tabId === this.activeTabId) return;
    const target = this.tabs.find((tab) => tab.id === tabId);
    if (!target) return;

    this.switching = true;
    try {
      this.snapshotCurrentTabBytes();
      this.activeTabId = target.id;
      this.render();
      await this.host.restoreTabDocument(target);
      this.eventBus.emit('tab-activated', target);
    } finally {
      this.switching = false;
    }
  }

  async closeTab(tabId: string): Promise<void> {
    if (this.switching || this.closing) return;
    const tab = this.tabs.find((entry) => entry.id === tabId);
    if (!tab) return;
    this.closing = true;
    try {
      if (!await this.confirmCloseIfDirty(tab)) return;
    } finally {
      this.closing = false;
    }
    // the tab list may have changed while the dialog was open
    const index = this.tabs.indexOf(tab);
    if (index === -1) return;
    const wasActive = this.activeTabId === tabId;
    this.tabs.splice(index, 1);

    if (this.tabs.length === 0) {
      this.activeTabId = null;
      this.render();
      await this.host.onAllTabsClosed();
      return;
    }

    if (wasActive) {
      const nextTab = this.tabs[Math.min(index, this.tabs.length - 1)];
      this.activeTabId = null;
      await this.activateTab(nextTab.id);
    } else {
      this.render();
    }
  }

  private async confirmCloseIfDirty(tab: DocumentTabEntry): Promise<boolean> {
    if (!tab.dirty || !this.host.confirmCloseDirtyTab) return true;
    if (tab.id !== this.activeTabId) await this.activateTab(tab.id);
    if (tab.id !== this.activeTabId) return false;
    return this.host.confirmCloseDirtyTab(tab);
  }

  async createNewTab(format?: DocumentFormat): Promise<void> {
    if (this.switching) return;
    this.switching = true;
    try {
      this.snapshotCurrentTabBytes();
      const targetFormat = format ?? this.getActiveTab()?.format ?? 'hwp';
      const created = await this.host.createBlankTabDocument(targetFormat);
      if (!created) return;
      this.upsertActiveDocument({
        docId: created.docId ?? null,
        title: created.title,
        sourcePath: null,
        format: created.format ?? targetFormat,
        dirty: false,
        bytes: created.bytes,
        docInfo: created.docInfo,
      });
    } finally {
      this.switching = false;
    }
  }

  private snapshotCurrentTabBytes(): void {
    const current = this.getActiveTab();
    if (!current) return;
    if (!current.dirty && current.bytes && current.bytes.byteLength > 0) return;
    try {
      const exported = this.host.exportHwpBytes();
      if (exported.byteLength > 0) {
        current.bytes = exported;
      }
    } catch {
      // Preserve last valid snapshot if the document engine is mid-swap.
    }
  }

  private render(): void {
    const bar = this.barEl;
    if (!bar) return;
    bar.replaceChildren();

    for (const tab of this.tabs) {
      const item = document.createElement('div');
      item.className = `hop-doc-tab${tab.id === this.activeTabId ? ' is-active' : ''}`;
      item.setAttribute('role', 'tab');
      item.setAttribute('aria-selected', String(tab.id === this.activeTabId));
      item.setAttribute('data-format', tab.format);
      item.title = tab.sourcePath ?? tab.title;

      const label = document.createElement('span');
      label.className = 'hop-doc-tab-title';
      label.textContent = `${tab.dirty ? '• ' : ''}${tab.title}`;

      const closeBtn = document.createElement('button');
      closeBtn.type = 'button';
      closeBtn.className = 'hop-doc-tab-close';
      closeBtn.setAttribute('aria-label', t('hop.brandingLeaks.tabClose', { title: tab.title }));
      closeBtn.textContent = '×';
      closeBtn.addEventListener('click', (event) => {
        event.stopPropagation();
        void this.closeTab(tab.id);
      });

      const badge = document.createElement('span');
      badge.className = 'hop-doc-tab-badge';
      badge.setAttribute('data-format', tab.format);
      badge.textContent = tab.format.toUpperCase();

      item.addEventListener('click', () => {
        void this.activateTab(tab.id);
      });

      item.append(label, closeBtn, badge);
      bar.appendChild(item);
    }

    const addBtn = document.createElement('button');
    addBtn.type = 'button';
    addBtn.className = 'hop-doc-tab-add';
    addBtn.title = t('hop.brandingLeaks.tabNew');
    addBtn.setAttribute('aria-label', t('hop.brandingLeaks.tabNew'));
    addBtn.textContent = '+';
    addBtn.addEventListener('click', () => {
      void this.createNewTab();
    });

    const openBtn = document.createElement('button');
    openBtn.type = 'button';
    openBtn.className = 'hop-doc-tab-open';
    openBtn.title = t('hop.common.open');
    openBtn.setAttribute('aria-label', t('hop.brandingLeaks.tabOpenFile'));
    openBtn.textContent = '📂';
    openBtn.addEventListener('click', () => {
      this.snapshotCurrentTabBytes();
      void this.host.openFileInNewTab();
    });

    bar.append(addBtn, openBtn);
  }
}
