import type { CommandDef, CommandDispatcher } from '@/upstream/commands';
import type { EventBus } from '@/upstream/core';
import { t } from '../../hop-i18n';
import { emitToolCommand, toolCanExecute } from '../bridges/tools-router';
import { computeDocumentStats, type DocumentStats, type WordCountWasmLike } from './word-count-core';

export const WORD_COUNT_OPEN_EVENT = 'hop-word-count-open';
const SHOW_LIVE_STORAGE_KEY = 'hop.wordCount.showLive';

export const wordCountCommand: CommandDef = {
  id: 'tools:word-count',
  label: t('hop.wordCount.title'),
  canExecute: (ctx) => toolCanExecute(ctx.hasDocument),
  execute(services) {
    emitToolCommand(services.eventBus, 'tools:word-count', WORD_COUNT_OPEN_EVENT);
  },
};

export interface WordCountOptions {
  wasm: WordCountWasmLike;
  eventBus: EventBus;
  dispatcher: CommandDispatcher;
  statusBar?: HTMLElement | null;
}

export interface WordCountController {
  statusButton: HTMLButtonElement | null;
  refresh(): void;
  openDialog(): void;
  closeDialog(): void;
  getLastStats(): DocumentStats;
  destroy(): void;
}

function readShowLivePref(): boolean {
  try {
    return globalThis.localStorage?.getItem(SHOW_LIVE_STORAGE_KEY) !== 'false';
  } catch {
    return true;
  }
}

function writeShowLivePref(value: boolean): void {
  try {
    globalThis.localStorage?.setItem(SHOW_LIVE_STORAGE_KEY, String(value));
  } catch {
    // Ignore storage quota / private mode failures.
  }
}

export function mountWordCount(options: WordCountOptions): WordCountController {
  const { wasm, eventBus, dispatcher } = options;
  const statusBar = options.statusBar ?? document.getElementById('status-bar');
  let showLive = readShowLivePref();
  let lastStats: DocumentStats = computeDocumentStats(wasm);
  let refreshTimer: number | null = null;
  let backdropEl: HTMLElement | null = null;

  let statusButton: HTMLButtonElement | null = null;
  if (statusBar) {
    statusButton = document.createElement('button');
    statusButton.id = 'sb-word-count';
    statusButton.type = 'button';
    statusButton.className = 'stb-item hop-sb-word-count';
    statusButton.title = t('hop.wordCount.title');
    statusButton.hidden = true;
    statusButton.addEventListener('click', () => dispatcher.dispatch('tools:word-count'));
    const sbRight = statusBar.querySelector('.stb-right');
    statusBar.insertBefore(statusButton, sbRight);
  }

  const updateStatusLabel = () => {
    lastStats = computeDocumentStats(wasm);
    if (!statusButton) return;
    if (lastStats.pages === 0 || !showLive) {
      statusButton.hidden = true;
      return;
    }
    statusButton.hidden = false;
    statusButton.textContent = t('hop.wordCount.statusCompact', {
      words: lastStats.words.toLocaleString(),
      chars: lastStats.charsWithoutSpaces.toLocaleString(),
    });
  };

  const scheduleRefresh = (delayMs = 260) => {
    if (refreshTimer !== null) window.clearTimeout(refreshTimer);
    refreshTimer = window.setTimeout(() => {
      refreshTimer = null;
      updateStatusLabel();
    }, delayMs);
  };

  const closeDialog = () => {
    if (!backdropEl) return;
    backdropEl.remove();
    backdropEl = null;
  };

  const openDialog = () => {
    closeDialog();
    lastStats = computeDocumentStats(wasm);
    const backdrop = document.createElement('div');
    backdrop.id = 'hop-word-count-backdrop';
    backdrop.className = 'hop-wc-backdrop';
    backdrop.addEventListener('click', (e) => {
      if (e.target === backdrop) closeDialog();
    });

    const dialog = document.createElement('div');
    dialog.id = 'hop-word-count-dialog';
    dialog.className = 'hop-wc-dialog';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');
    dialog.setAttribute('aria-label', t('hop.wordCount.title'));

    const header = document.createElement('div');
    header.className = 'hop-wc-header';
    const title = document.createElement('h3');
    title.textContent = t('hop.wordCount.title');
    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.className = 'hop-wc-close';
    closeBtn.setAttribute('aria-label', t('hop.wordCount.close'));
    closeBtn.textContent = '✕';
    closeBtn.addEventListener('click', closeDialog);
    header.append(title, closeBtn);

    const grid = document.createElement('dl');
    grid.className = 'hop-wc-grid';
    const rows: [string, string][] = [
      [t('hop.wordCount.pages'), lastStats.pages.toLocaleString()],
      [t('hop.wordCount.words'), lastStats.words.toLocaleString()],
      [t('hop.wordCount.charsWithSpaces'), lastStats.charsWithSpaces.toLocaleString()],
      [t('hop.wordCount.charsWithoutSpaces'), lastStats.charsWithoutSpaces.toLocaleString()],
      [t('hop.wordCount.paragraphs'), lastStats.paragraphs.toLocaleString()],
      [t('hop.wordCount.readingTime'), t('hop.wordCount.minutes', { count: lastStats.readingMinutes })],
    ];
    for (const [label, value] of rows) {
      const dt = document.createElement('dt');
      dt.textContent = label;
      const dd = document.createElement('dd');
      dd.textContent = value;
      grid.append(dt, dd);
    }

    const footer = document.createElement('div');
    footer.className = 'hop-wc-footer';
    const toggleLabel = document.createElement('label');
    toggleLabel.className = 'hop-wc-toggle';
    const checkbox = document.createElement('input');
    checkbox.type = 'checkbox';
    checkbox.checked = showLive;
    checkbox.addEventListener('change', () => {
      showLive = checkbox.checked;
      writeShowLivePref(showLive);
      updateStatusLabel();
    });
    const toggleText = document.createElement('span');
    toggleText.textContent = t('hop.wordCount.showInStatus');
    toggleLabel.append(checkbox, toggleText);

    const okBtn = document.createElement('button');
    okBtn.type = 'button';
    okBtn.className = 'hop-wc-ok';
    okBtn.textContent = t('hop.wordCount.close');
    okBtn.addEventListener('click', closeDialog);
    footer.append(toggleLabel, okBtn);

    dialog.append(header, grid, footer);
    backdrop.appendChild(dialog);
    backdrop.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        closeDialog();
      }
    });
    backdropEl = backdrop;
    document.body.appendChild(backdrop);
    okBtn.focus();
  };

  const unsubs = [
    eventBus.on(WORD_COUNT_OPEN_EVENT, openDialog),
    eventBus.on('document-view-loaded', () => scheduleRefresh(0)),
    eventBus.on('tab-activated', () => scheduleRefresh(0)),
    eventBus.on('document-changed', () => scheduleRefresh(300)),
    eventBus.on('document-swapped', () => {
      closeDialog();
      if (statusButton) statusButton.hidden = true;
    }),
  ];

  updateStatusLabel();

  return {
    statusButton,
    refresh: updateStatusLabel,
    openDialog,
    closeDialog,
    getLastStats: () => lastStats,
    destroy() {
      if (refreshTimer !== null) window.clearTimeout(refreshTimer);
      for (const unsub of unsubs) unsub?.();
      closeDialog();
      statusButton?.remove();
    },
  };
}
