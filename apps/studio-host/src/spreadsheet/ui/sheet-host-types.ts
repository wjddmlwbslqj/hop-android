import type { PrintOrientation } from '../../ui/print-job';
import type { ChartSpec } from '../../charts/chart-spec';
import type { WorkspaceTransferHub } from '../../host/workspace-transfer';
import type { RangeCoord } from '../engine/cell-ref';
import type { SampleWorkbookId } from '../engine/sample-workbooks';
import type { Workbook } from '../engine/workbook-model';
import type { SheetSpeechScope, SheetSpeechUnitInfo } from '../speech/sheet-speech-source';
import type { SelectionAggregate, WorkbookStats } from '../stats/workbook-stats';
import type { SheetTableSnapshot } from '../table-insert';
import type { TableTransferOptions } from '../transfer/table-transfer';
import type { SheetInsightsController } from './sheet-insights-types';
import type { SheetTransferTable } from '../transfer/types';

export interface SheetTableTransferPayload {
  title: string;
  headers: string[];
  rows: string[][];
  snapshot: SheetTableSnapshot;
}

export interface SheetHostOptions {
  studioRoot?: HTMLElement | null;
  onInsertTableIntoDocument: (payload: SheetTableTransferPayload) => Promise<void> | void;
  onExitToDocuments: () => void;
  onOpenFilePicker: () => void;
  onStatusMessage?: (message: string) => void;
  /** Receivers of "send to slide / document"; defaults to the process-wide hub. */
  hub?: WorkspaceTransferHub;
  /**
   * Opens the system print dialog for the print container the host just built (desktop: the webview
   * print command, Android: the native print service). Receives the job name. Default: `window.print()`.
   */
  print?: (jobName: string, orientation: PrintOrientation) => void | Promise<void>;
  /** Saves `.xlsx` / `.csv` bytes to a mounted remote drive when bound; returns true if handled. */
  onSaveBytes?: (bytes: Uint8Array, fileName: string, format: 'xlsx' | 'csv') => Promise<boolean>;
  /** Notifies the shell when a new/local workbook replaces the active one (to clear drive binding). */
  onWorkbookReset?: () => void;
}

/** The real selection: sheet, normalized range and the active (cursor) cell. */
export interface SheetSelectionInfo {
  sheetIndex: number;
  range: RangeCoord;
  active: { row: number; col: number };
}

/** What `print` covers: everything the sheet holds, or the current selection. */
export type SheetPrintScope = 'sheet' | 'selection';

export interface SheetViewModeState {
  dark: boolean;
  focus: boolean;
}

export type SheetViewModeListener = (state: SheetViewModeState) => void;

export interface SheetSpeechOptions {
  /** 'selection' (default): the selected cells, a single cell reads its table. 'sheet': the whole used range. */
  scope?: SheetSpeechScope;
}

/** Workbook counters plus the aggregate of the current selection, for the statistics popup. */
export interface SheetStats {
  sheetIndex: number;
  sheetName: string;
  workbook: WorkbookStats;
  selection: SelectionAggregate;
}

export type { SheetSpeechScope, SheetSpeechUnitInfo };

export type SheetChangeKind = 'edit' | 'selection' | 'load' | 'save';

export interface SheetChangeEvent {
  kind: SheetChangeKind;
  /** True when the workbook differs from what was last opened / saved. */
  dirty: boolean;
}

export type SheetChangeListener = (event: SheetChangeEvent) => void;

/** A chart ready to leave the sheet (what "send chart" would deliver). */
export interface SheetChartTransferInfo {
  spec: ChartSpec;
  sourceLabel: string;
  chartId?: string;
  adHoc: boolean;
  truncated?: { categories?: number; series?: number };
}

export interface SheetHostController extends SheetInsightsController {
  element: HTMLElement;
  isVisible(): boolean;
  show(): void;
  hide(): void;
  openBlank(): void;
  openSample(id: SampleWorkbookId): void;
  openFileBytes(bytes: Uint8Array, fileName: string): Promise<void>;
  /** The live workbook. It is REPLACED by undo/redo/open: never cache it. */
  getWorkbook(): Workbook;
  exportXlsxBytes(): Promise<Uint8Array>;
  destroy(): void;

  // ---- extension points (find/replace, send actions, Tell Me, stats, read aloud, print ...)
  getSelection(): SheetSelectionInfo;
  /** Select the cell, switch sheet when asked, scroll it into view. */
  focusCell(row: number, col: number, opts?: { sheetIndex?: number }): void;
  selectRange(range: RangeCoord, opts?: { sheetIndex?: number }): void;
  /** Runs a `sheet:*` command (see `sheet-command-ids.ts`). Returns false for an unknown id. */
  runCommand(id: string): boolean;
  /** Fires after every edit, selection change, load and save. Returns the unsubscribe function. */
  onChange(listener: SheetChangeListener): () => void;
  isDirty(): boolean;
  /** Marks the current content as saved (the host calls this after its own `.xlsx` export). */
  markSaved(): void;
  openFind(opts?: { replace?: boolean }): void;
  closeFind(): void;
  /** Table around the real selection with formatted text (single cell auto-expands). */
  getTransferTable(opts?: TableTransferOptions): SheetTransferTable | null;
  /** The selected chart, or one built from the selection. */
  getTransferChart(opts?: { preferSelected?: boolean }): SheetChartTransferInfo | null;

  // ---- read aloud, statistics, view modes, print (the shared popups / commands wire these up)
  /** Sentences to read aloud with the cell each belongs to. [] when there is nothing to read. */
  getSpeechUnits(opts?: SheetSpeechOptions): SheetSpeechUnitInfo[];
  /** Sheet count, used / formula / error cells, charts, and sum / average / min / max of the selection. */
  getStats(): SheetStats;
  /** Sheet-only dark surface (cells keep the colors the user gave them). */
  setDarkMode(enabled: boolean): void;
  isDarkMode(): boolean;
  /** Hides the ribbon, formula bar and status bar; the exit button or Esc restores everything. Ignored while the sheet is hidden. */
  setFocusMode(enabled: boolean): void;
  isFocusMode(): boolean;
  /** Fires after dark / focus mode changes, including Esc and the exit button. Returns the unsubscribe function. */
  onViewModeChange(listener: SheetViewModeListener): () => void;
  /**
   * Builds the print-only container for the used range (`'sheet'`) or the selection and opens the
   * print dialog ("Save as PDF" there). Resolves false when there was nothing to print.
   */
  print(scope?: SheetPrintScope): Promise<boolean>;
}
