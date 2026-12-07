import type { EventBus } from '@/upstream/core';
import type { CommandDispatcher } from '@/upstream/commands';
import type { DocumentFormat } from '../core/document-files';
import { t } from '../hop-i18n';
import { closeToolbarPopup } from '../ui/toolbar-popup';
import {
  mountWordRibbon,
  type WordRibbonController,
  type WordRibbonInputHandlerLike,
  type WordRibbonTabId,
  type WordRibbonWasmLike,
} from './word-ribbon';

export type EditorUiMode = 'hancom' | 'word';

export interface DocumentFormatModeOptions {
  wasm: WordRibbonWasmLike;
  eventBus: EventBus;
  dispatcher: CommandDispatcher;
  studioRoot?: HTMLElement | null;
  statusBar?: HTMLElement | null;
  beforeEditorEl?: HTMLElement | null;
  getInputHandler?: () => WordRibbonInputHandlerLike | null;
  getCanvasView?: () => { loadDocument?: () => Promise<void> } | null;
}

export interface DocumentFormatModeController {
  ribbonElement: HTMLElement;
  badgeElement: HTMLElement | null;
  setFormat(format: DocumentFormat): void;
  getFormat(): DocumentFormat;
  getUiMode(): EditorUiMode;
  setEnabled(enabled: boolean): void;
  setActiveWordTab(tabId: WordRibbonTabId): void;
  getActiveWordTab(): WordRibbonTabId;
  syncFonts(docFonts?: string[]): void;
  destroy(): void;
}

export function uiModeForFormat(format: DocumentFormat): EditorUiMode {
  return format === 'docx' ? 'word' : 'hancom';
}

function badgeLabelForFormat(format: DocumentFormat): string {
  if (format === 'docx') return t('hop.format.badgeDocx');
  if (format === 'hwpx') return t('hop.format.badgeHwpx');
  return t('hop.format.badgeHwp');
}

export function mountDocumentFormatMode(
  options: DocumentFormatModeOptions,
): DocumentFormatModeController {
  const studioRoot = options.studioRoot ?? document.getElementById('studio-root');
  const statusBar = options.statusBar ?? document.getElementById('status-bar');
  const beforeEditorEl = options.beforeEditorEl ?? document.getElementById('hop-editor-row');

  const ribbon: WordRibbonController = mountWordRibbon({
    wasm: options.wasm,
    eventBus: options.eventBus,
    dispatcher: options.dispatcher,
    getInputHandler: options.getInputHandler,
    getCanvasView: options.getCanvasView,
  });

  if (studioRoot) {
    studioRoot.insertBefore(ribbon.element, beforeEditorEl ?? null);
  }

  let badgeEl: HTMLElement | null = null;
  if (statusBar) {
    badgeEl = document.createElement('span');
    badgeEl.id = 'sb-format-badge';
    badgeEl.className = 'stb-item hop-format-badge';
    const sbPage = statusBar.querySelector?.('#sb-page') ?? null;
    statusBar.insertBefore(badgeEl, sbPage);
  }

  let currentFormat: DocumentFormat = 'hwp';
  let currentMode: EditorUiMode = 'hancom';

  const applyFormat = (format: DocumentFormat) => {
    currentFormat = format;
    currentMode = uiModeForFormat(format);
    closeToolbarPopup();
    if (studioRoot) {
      studioRoot.dataset.docFormat = format;
      studioRoot.dataset.uiMode = currentMode;
    }
    if (badgeEl) {
      badgeEl.dataset.format = format;
      badgeEl.textContent = badgeLabelForFormat(format);
    }
    options.eventBus.emit('document-format-changed', { format, uiMode: currentMode });
  };

  applyFormat('hwp');

  return {
    ribbonElement: ribbon.element,
    badgeElement: badgeEl,
    setFormat: applyFormat,
    getFormat: () => currentFormat,
    getUiMode: () => currentMode,
    setEnabled: (enabled) => ribbon.setEnabled(enabled),
    setActiveWordTab: (tabId) => ribbon.setActiveTab(tabId),
    getActiveWordTab: () => ribbon.getActiveTab(),
    syncFonts: (docFonts) => ribbon.syncFonts(docFonts),
    destroy() {
      ribbon.destroy();
      badgeEl?.remove();
    },
  };
}
