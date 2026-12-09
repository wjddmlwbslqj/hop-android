/**
 * Public surface of the sheet "insights" tools (statistics popup, read aloud) on the host controller.
 * Types only, so `sheet-host-types.ts` can extend it without importing any DOM module.
 */
import type { SheetSpeechState } from '../speech/sheet-speech-session';
import type { SheetSpeechScope } from '../speech/sheet-speech-source';

export type { SheetSpeechState };

export interface SheetInsightsController {
  openStats(): void;
  closeStats(): void;
  isStatsOpen(): boolean;

  /**
   * Read the selected rows aloud (a single cell reads its table), or the whole sheet with `scope: 'sheet'`.
   * False when nothing was started (no speech engine / nothing to read: the bar says why).
   */
  startReadAloud(opts?: { scope?: SheetSpeechScope }): boolean;
  stopReadAloud(): void;
  /** true while a sentence is being spoken (not while paused or idle) */
  isReadingAloud(): boolean;
  getReadAloudState(): SheetSpeechState;
}
