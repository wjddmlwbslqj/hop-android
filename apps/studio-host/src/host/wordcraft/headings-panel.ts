import type { CommandDef } from '@/upstream/commands';
import type { EventBus } from '@/upstream/core';
import { t } from '../../hop-i18n';
import {
  extractDocumentHeadings,
  hasChildHeading,
  visibleHeadingIndices,
  type DocumentHeading,
  type HeadingsWasmLike,
} from './headings-core';

export const HEADINGS_PANEL_TOGGLE_EVENT = 'hop-headings-panel-toggle';
const AUTO_DETECT_STORAGE_KEY = 'hop.headings.autoDetect';

export const headingsPanelCommand: CommandDef = {
  id: 'view:headings-panel',
  label: t('hop.headings.title'),
  canExecute: (ctx) => ctx.hasDocument,
  execute(services) {
    services.eventBus.emit(HEADINGS_PANEL_TOGGLE_EVENT);
  },
};

export interface HeadingsInputHandlerLike {
  cursor?: {
    clearSelection?(): void;
    moveTo?(pos: { sectionIndex: number; paragraphIndex: number; charOffset: number }): void;
  };
  updateCaret?(): void;
  focus?(): void;
}

export interface HeadingsWasmBridge extends HeadingsWasmLike {
  getPageOfPosition?(sec: number, para: number): { ok?: boolean; page?: number };
}

export interface HeadingsPanelOptions {
  wasm: HeadingsWasmBridge;
  eventBus: EventBus;
  getInputHandler?: () => HeadingsInputHandlerLike | null;
  getCanvasView?: () => { gotoPage?(page: number): boolean } | null;
  editorRow?: HTMLElement | null;
}

export interface HeadingsPanelController {
  element: HTMLElement;
  isOpen(): boolean;
  setOpen(open: boolean): void;
  toggle(): void;
  refresh(): void;
  getHeadings(): DocumentHeading[];
  destroy(): void;
}

function readAutoDetectPref(): boolean {
  try {
    return globalThis.localStorage?.getItem(AUTO_DETECT_STORAGE_KEY) !== 'false';
  } catch {
    return true;
  }
}

function writeAutoDetectPref(val: boolean): void {
  try {
    globalThis.localStorage?.setItem(AUTO_DETECT_STORAGE_KEY, String(val));
  } catch {
    // Ignore storage errors.
  }
}

export function mountHeadingsPanel(options: HeadingsPanelOptions): HeadingsPanelController {
  const { wasm, eventBus } = options;
  const editorRow = options.editorRow ?? document.getElementById('hop-editor-row');

  const panel = document.createElement('aside');
  panel.id = 'hop-headings-panel';
  panel.className = 'hop-headings-panel';
  panel.setAttribute('aria-label', t('hop.headings.title'));
  panel.hidden = true;

  const header = document.createElement('div');
  header.className = 'hop-hp-header';
  const title = document.createElement('span');
  title.className = 'hop-hp-title';
  title.textContent = t('hop.headings.title');
  const closeBtn = document.createElement('button');
  closeBtn.type = 'button';
  closeBtn.className = 'hop-hp-close';
  closeBtn.title = t('hop.wordCount.close');
  closeBtn.setAttribute('aria-label', t('hop.wordCount.close'));
  closeBtn.textContent = '✕';
  header.append(title, closeBtn);

  const list = document.createElement('div');
  list.className = 'hop-hp-list';

  const footer = document.createElement('label');
  footer.className = 'hop-hp-footer';
  const autoCheck = document.createElement('input');
  autoCheck.type = 'checkbox';
  autoCheck.checked = readAutoDetectPref();
  const autoLabel = document.createElement('span');
  autoLabel.textContent = t('hop.headings.autoDetect');
  footer.append(autoCheck, autoLabel);

  panel.append(header, list, footer);
  editorRow?.appendChild(panel);

  let isOpen = false;
  let headings: DocumentHeading[] = [];
  let selectedId: string | null = null;
  const collapsedIds = new Set<string>();
  let refreshTimer: number | null = null;

  const jumpToHeading = (heading: DocumentHeading) => {
    selectedId = heading.id;
    renderTree();
    const ih = options.getInputHandler?.();
    ih?.cursor?.clearSelection?.();
    ih?.cursor?.moveTo?.({
      sectionIndex: heading.sectionIndex,
      paragraphIndex: heading.paragraphIndex,
      charOffset: 0,
    });
    ih?.updateCaret?.();
    ih?.focus?.();
    const pageRes = wasm.getPageOfPosition?.(heading.sectionIndex, heading.paragraphIndex);
    if (pageRes?.ok && typeof pageRes.page === 'number') {
      options.getCanvasView?.()?.gotoPage?.(pageRes.page);
    }
  };

  const renderTree = () => {
    list.replaceChildren();
    if (headings.length === 0) {
      const empty = document.createElement('div');
      empty.className = 'hop-hp-empty';
      empty.textContent = t('hop.headings.empty');
      list.appendChild(empty);
      return;
    }
    const visible = visibleHeadingIndices(headings, collapsedIds);
    for (const idx of visible) {
      const h = headings[idx];
      const row = document.createElement('div');
      row.className = `hop-hp-item is-level-${h.level}${selectedId === h.id ? ' is-active' : ''}`;
      row.dataset.headingId = h.id;

      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'hop-hp-jump';
      btn.textContent = h.text;
      btn.title = h.text;
      btn.addEventListener('mousedown', (e) => e.preventDefault());
      btn.addEventListener('click', () => jumpToHeading(h));
      row.appendChild(btn);

      if (hasChildHeading(headings, idx)) {
        const collapsed = collapsedIds.has(h.id);
        const chev = document.createElement('button');
        chev.type = 'button';
        chev.className = 'hop-hp-chevron';
        chev.textContent = collapsed ? '▸' : '▾';
        chev.setAttribute('aria-expanded', String(!collapsed));
        chev.addEventListener('mousedown', (e) => e.preventDefault());
        chev.addEventListener('click', (e) => {
          e.stopPropagation();
          if (collapsedIds.has(h.id)) collapsedIds.delete(h.id);
          else collapsedIds.add(h.id);
          renderTree();
        });
        row.appendChild(chev);
      }

      list.appendChild(row);
    }
  };

  const refresh = () => {
    headings = extractDocumentHeadings(wasm, { autoDetect: autoCheck.checked });
    renderTree();
  };

  const setOpen = (next: boolean) => {
    isOpen = next && (wasm.pageCount || 0) > 0;
    panel.hidden = !isOpen;
    if (isOpen) refresh();
  };

  closeBtn.addEventListener('click', () => setOpen(false));
  autoCheck.addEventListener('change', () => {
    writeAutoDetectPref(autoCheck.checked);
    refresh();
  });

  const scheduleRefresh = (delayMs = 260) => {
    if (!isOpen) return;
    if (refreshTimer !== null) window.clearTimeout(refreshTimer);
    refreshTimer = window.setTimeout(() => {
      refreshTimer = null;
      refresh();
    }, delayMs);
  };

  const unsubs = [
    eventBus.on(HEADINGS_PANEL_TOGGLE_EVENT, () => setOpen(!isOpen)),
    eventBus.on('document-view-loaded', () => scheduleRefresh(0)),
    eventBus.on('tab-activated', () => scheduleRefresh(0)),
    eventBus.on('document-changed', () => scheduleRefresh(350)),
    eventBus.on('document-swapped', () => {
      headings = [];
      selectedId = null;
      collapsedIds.clear();
      if (isOpen) renderTree();
    }),
  ];

  return {
    element: panel,
    isOpen: () => isOpen,
    setOpen,
    toggle: () => setOpen(!isOpen),
    refresh,
    getHeadings: () => headings,
    destroy() {
      if (refreshTimer !== null) window.clearTimeout(refreshTimer);
      for (const unsub of unsubs) unsub?.();
      panel.remove();
    },
  };
}
