/**
 * Public surface of the slide "insights" tools (statistics popup, read aloud, export dialog) on the host controller.
 * Types only, so `slide-host-types.ts` can extend it without importing any DOM module.
 */
import type { ExportFormat, HandoutExportOptions, MarkdownExportOptions } from '../model/export-options';
import type { DeckStats } from '../model/slide-stats';
import type { SpeechSessionState } from '../model/speech-session';
import type { ExportOutcome } from './slide-export-actions';

export interface SlideExportOverrides {
  markdown?: Partial<MarkdownExportOptions>;
  handout?: Partial<HandoutExportOptions>;
}

export interface SlideInsightsController {
  /** statistics of the live deck: exactly the numbers the statistics popup shows */
  getStats(): DeckStats;
  openStats(): void;
  closeStats(): void;
  isStatsOpen(): boolean;

  /** read the active slide aloud; false when nothing was started (no speech engine / nothing to read: the bar says why) */
  startReadAloud(): boolean;
  stopReadAloud(): void;
  /** true while a sentence is being spoken (not while paused or idle) */
  isReadingAloud(): boolean;
  getReadAloudState(): SpeechSessionState;

  /** open the export dialog (Markdown / handout / PNG ZIP) with `format` preselected */
  openExportDialog(format?: ExportFormat): void;
  closeExportDialog(): void;
  isExportDialogOpen(): boolean;
  /** run an export without the dialog (saved options + `overrides`); never throws, resolves with the outcome */
  runExport(format: ExportFormat, overrides?: SlideExportOverrides): Promise<ExportOutcome>;
}
