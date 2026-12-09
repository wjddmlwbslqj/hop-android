/**
 * Composition of the sheet's "insights" tools: the statistics popup and read aloud. Owns no behaviour of its own; it
 * wires the dialog, the reader and the grid highlight to the host context:
 *
 *  - every host change (edit / selection / load) is forwarded to both, so the popup stays live and a reading stops
 *    when the selection moves, the rows it reads change or the workbook is replaced;
 *  - the row being read is a highlight + scroll in the grid, never the user's selection;
 *  - `stopAll()` (workspace hidden) closes the popup and stops the reading.
 */
import { createSheetStatsDialog, type SheetStatsDialog } from './sheet-stats-dialog';
import { createSheetReader, type SheetReader } from './sheet-speech-reader';
import { isSpeakingCell } from '../speech/sheet-speech-highlight';
import { selectionInfo, type SheetHostContext } from './sheet-host-context';
import type { SheetStats } from './sheet-host-types';
import type { SheetInsightsController } from './sheet-insights-types';
import { collectSpeechUnitsFor } from './sheet-tools-actions';
import type { SheetSpeechState, SheetSpeechTarget } from '../speech/sheet-speech-session';

export interface SheetInsights {
  controller: SheetInsightsController;
  /** put the read-aloud bar into the workspace, right before `before` (the sheet tabs) */
  mount(parent: HTMLElement, before: HTMLElement): void;
  /** the grid asks this for every cell it paints */
  isSpeakingCell(row: number, col: number): boolean;
  /** the workspace is being hidden: close the popup, stop the reading */
  stopAll(): void;
  destroy(): void;
}

const READ_BUTTON = '[data-sh-action="read-aloud"]';

/** The ribbon's read-aloud button is pressed while a reading is going (a "done" notice does not count). */
function syncReadButtons(root: HTMLElement, state: SheetSpeechState): void {
  const on = state.visible && state.phase !== 'idle';
  root.querySelectorAll(READ_BUTTON).forEach((button) => {
    button.classList.toggle('is-active', on);
    button.setAttribute('aria-pressed', String(on));
  });
}

/** Repaint the grid with the new highlight and bring its row into view (the cards view has no rows to light). */
function showHighlight(ctx: SheetHostContext, target: SheetSpeechTarget | null): void {
  const grid = ctx.parts.grid;
  if (!grid || ctx.state.cardsOpen) return;
  if (target && target.sheetIndex === ctx.state.workbook.activeSheetIndex) grid.scrollCellIntoView(target.row, target.col);
  grid.render();
}

export function createSheetInsights(ctx: SheetHostContext, getStats: () => SheetStats): SheetInsights {
  let speaking: SheetSpeechTarget | null = null;

  const stats: SheetStatsDialog = createSheetStatsDialog({ getStats });
  const reader: SheetReader = createSheetReader({
    collect: (scope, selection) => collectSpeechUnitsFor(ctx, scope, selection),
    currentSelection: () => {
      const { sheetIndex, range } = selectionInfo(ctx);
      return { sheetIndex, range };
    },
    reveal: (target) => {
      speaking = target;
      showHighlight(ctx, target);
    },
    onState: (state) => syncReadButtons(ctx.root, state),
  });

  // Android keeps a backgrounded WebView's speech running: stop it when the app leaves the screen.
  const onHidden = () => {
    if (document.visibilityState === 'hidden' && reader.getState().visible) reader.stop();
  };
  document.addEventListener('visibilitychange', onHidden);
  const unsubscribe = ctx.addListener(({ kind }) => {
    stats.onSheetChange(kind);
    if (kind === 'edit' || kind === 'selection' || kind === 'load') reader.onSheetEvent(kind);
  });

  const controller: SheetInsightsController = {
    openStats: () => stats.open(),
    closeStats: () => stats.close(),
    isStatsOpen: () => stats.isOpen(),
    startReadAloud: (opts) => reader.start(opts?.scope),
    stopReadAloud: () => reader.stop(),
    // A paused reading still has a session to stop (Tell Me 'Stop reading' must stay enabled).
    isReadingAloud: () => reader.getState().visible,
    getReadAloudState: () => reader.getState(),
  };

  return {
    controller,
    mount: (parent, before) => reader.mount(parent, before),
    isSpeakingCell: (row, col) => isSpeakingCell(speaking, ctx.state.workbook.activeSheetIndex, row, col),
    stopAll() {
      stats.close();
      reader.stop();
    },
    destroy() {
      unsubscribe();
      document.removeEventListener('visibilitychange', onHidden);
      stats.destroy();
      reader.destroy();
    },
  };
}
