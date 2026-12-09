/**
 * Slide "insights" of the host: the statistics popup (+ one-line summary in the status bar), read aloud and the
 * export dialog, wired to the host state. Composition only: behaviour lives in `slide-stats-dialog.ts`,
 * `slide-speech-reader.ts`, `slide-export-*.ts` and the pure models.
 *
 *  - the deck is REPLACED on undo / redo / open, so every callback re-reads `state.getDeck()`;
 *  - leaving the workspace (`hide`) or starting the presenter stops the reading and closes the dialogs;
 *  - the handout goes to the document workspace through the transfer hub (`doc.open-docx`), never by import.
 */
import { showToast } from '@/upstream/ui';
import { detectDesktopPlatform } from '../../core/platform';
import { getLocale, t } from '../../hop-i18n';
import { workspaceTransferHub, type WorkspaceTransferHub } from '../../host/workspace-transfer';
import type { ExportPlatform } from '../io/export-files';
import { loadExportOptions, normalizeExportOptions, type ExportFormat, type SlideExportOptions, type StorageLike } from '../model/export-options';
import { findSlideById } from '../model/slide-edit-ops';
import { computeDeckStats } from '../model/slide-stats';
import { buildStatsViewModel } from '../model/slide-stats-view';
import { runSlideExport, type ExportActionDeps, type ExportOutcome } from './slide-export-actions';
import { createSlideExportDialog, outcomeMessage } from './slide-export-dialog';
import type { NotesBar } from './slide-host-notes';
import type { SlideViewState } from './slide-host-panels';
import { deliverFile } from './slide-host-files';
import type { SlideHostChangeReason, SlideHostState } from './slide-host-state';
import type { SlideExportOverrides, SlideInsightsController } from './slide-insights-types';
import type { SlideRibbonCallbacks } from './slide-ribbon';
import { createSlideReader } from './slide-speech-reader';
import { createSlideStatsDialog } from './slide-stats-dialog';

export interface SlideInsightsDeps {
  state: SlideHostState;
  view: Pick<SlideViewState, 'sorterOpen'>;
  /** full re-render + change notification (`syncAll`) */
  sync: () => void;
  /** the canvas viewport (holds the main stage) */
  canvasElement: HTMLElement;
  notes: Pick<NotesBar, 'element'>;
  /** test seams */
  deliver?: ExportActionDeps['deliver'];
  hub?: Pick<WorkspaceTransferHub, 'send'>;
  storage?: StorageLike | null;
}

export interface SlideInsights {
  mount(parts: { root: HTMLElement; statusBar: HTMLElement }): void;
  controller: SlideInsightsController;
  ribbon: Pick<SlideRibbonCallbacks, 'onStats' | 'onReadAloud' | 'onExportMore'>;
  /** the workspace is hidden, the presenter starts, ...: stop talking and close the dialogs */
  stopAll(): void;
  destroy(): void;
}

const SUMMARY_DELAY_MS = 300;
const SUMMARY_REASONS: ReadonlySet<SlideHostChangeReason> = new Set(['edit', 'deck']);

function defaultStorage(): StorageLike | null {
  try {
    return globalThis.localStorage ?? null;
  } catch {
    return null;
  }
}

export function createSlideInsights(deps: SlideInsightsDeps): SlideInsights {
  const { state } = deps;
  const storage = deps.storage === undefined ? defaultStorage() : deps.storage;
  const hub = deps.hub ?? workspaceTransferHub;
  const platform = (): ExportPlatform => (detectDesktopPlatform() === 'android' ? 'android' : 'other');
  let summaryButton: HTMLButtonElement | null = null;
  let summaryTimer: number | null = null;
  let unsubscribe: (() => void) | null = null;
  let headlessRunning = false;

  const getStats = () => computeDeckStats(state.getDeck());

  const goToSlideId = (slideId: string): boolean => {
    const found = findSlideById(state.getDeck(), slideId);
    if (!found) return false;
    deps.view.sorterOpen = false;
    state.setActiveSlide(found.index);
    deps.sync();
    return true;
  };

  const stats = createSlideStatsDialog({ getStats, goToSlide: goToSlideId });
  const reader = createSlideReader({
    getDeck: state.getDeck,
    activateSlide: (index) => {
      state.setActiveSlide(index);
      deps.sync();
    },
    viewport: deps.canvasElement,
    notesBar: deps.notes.element,
  });

  const exportDeps = (): ExportActionDeps => ({
    getDeck: state.getDeck,
    deliver: deps.deliver ?? deliverFile,
    openDocx: async (document, fileName) => hub.send('doc.open-docx', { document, fileName }),
    platform,
    tr: t,
  });
  const toast = (message: string) => showToast({ message });
  const exportDialog = createSlideExportDialog({
    storage,
    toast,
    run: (run) => runSlideExport(exportDeps(), run),
  });

  const refreshSummary = () => {
    summaryTimer = null;
    if (!summaryButton) return;
    const { summary } = buildStatsViewModel(getStats(), t, getLocale());
    summaryButton.textContent = summary;
    summaryButton.setAttribute('aria-label', `${t('hop.slideStats.statusSummaryTitle')}: ${summary}`);
  };
  const scheduleSummary = () => {
    if (summaryTimer !== null) window.clearTimeout(summaryTimer);
    summaryTimer = window.setTimeout(refreshSummary, SUMMARY_DELAY_MS);
  };

  const controller: SlideInsightsController = {
    getStats,
    openStats: () => stats.open(),
    closeStats: () => stats.close(),
    isStatsOpen: () => stats.isOpen(),
    startReadAloud: () => reader.start(),
    stopReadAloud: () => reader.stop(),
    isReadingAloud: () => reader.isReading(),
    getReadAloudState: () => reader.getState(),
    openExportDialog: (format) => exportDialog.open(format),
    closeExportDialog: () => exportDialog.close(),
    isExportDialogOpen: () => exportDialog.isOpen(),
    async runExport(format: ExportFormat, overrides?: SlideExportOverrides): Promise<ExportOutcome> {
      if (headlessRunning || exportDialog.isRunning()) return { kind: 'error', message: t('hop.slideExport.working') };
      headlessRunning = true;
      try {
        const saved = loadExportOptions(storage);
        const options: SlideExportOptions = normalizeExportOptions({
          format,
          markdown: { ...saved.markdown, ...overrides?.markdown },
          handout: { ...saved.handout, ...overrides?.handout },
        });
        const outcome = await runSlideExport(exportDeps(), { options, onProgress: () => undefined, isCancelled: () => false });
        const message = outcomeMessage(outcome);
        if (message) toast(message);
        return outcome;
      } finally {
        headlessRunning = false;
      }
    },
  };

  const stopAll = () => {
    reader.stop();
    stats.close();
    exportDialog.close();
  };

  return {
    mount({ root, statusBar }) {
      reader.mount(root, statusBar);
      const right = statusBar.querySelector('.hop-sl-status-right');
      if (right) {
        summaryButton = document.createElement('button');
        summaryButton.type = 'button';
        summaryButton.className = 'hop-sl-btn hop-sst-summary';
        summaryButton.dataset.slAction = 'stats-summary';
        summaryButton.title = t('hop.slideStats.statusSummaryTitle');
        summaryButton.addEventListener('click', () => stats.open());
        right.prepend(summaryButton);
        refreshSummary();
      }
      unsubscribe = state.onChange(({ reason }) => {
        reader.onHostChange(reason);
        stats.onHostChange(reason);
        if (SUMMARY_REASONS.has(reason)) scheduleSummary();
      });
    },
    controller,
    ribbon: {
      onStats: () => stats.open(),
      // a toggle: while the bar is up (reading, paused or showing a notice) the button closes it
      onReadAloud: () => {
        if (reader.getState().visible) reader.stop();
        else reader.start();
      },
      onExportMore: () => exportDialog.open(),
    },
    stopAll,
    destroy() {
      unsubscribe?.();
      if (summaryTimer !== null) window.clearTimeout(summaryTimer);
      stopAll();
      exportDialog.destroy();
      reader.destroy();
      summaryButton?.remove();
    },
  };
}
