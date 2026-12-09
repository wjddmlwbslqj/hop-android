/**
 * Public contract of the shared side sheet (the split-pane spreadsheet that builds tables and chart data).
 *
 * One controller = one open session in one container (document `#hop-editor-row`, slide `.hop-sl-main`, the
 * side canvas area, ...). Creating it shows the pane; `close()` removes it and every listener it installed.
 */
import type { ChartKind, ChartSpec } from '../../charts/chart-spec';
import type { TableSnapshot } from '../transfer/types';
import type { ChartIssue } from './chart-data';

export type SideSheetMode = 'table' | 'chart';

/** `columns`: series are columns (first row = series names, first column = categories). `rows`: transposed. */
export type ChartOrientation = 'columns' | 'rows';

export type SideSheetCloseReason = 'apply' | 'cancel' | 'destroy';

export type SideSheetResult =
  | {
      kind: 'table';
      /** VISIBLE (formatted) text of every cell plus bg/bold/color/align; formulas are already resolved. */
      snapshot: TableSnapshot;
      /** First row is a header row (setup checkbox, or `table.headerRow` for an existing table). */
      headerRow: boolean;
    }
  | {
      kind: 'chart';
      spec: ChartSpec;
      orientation: ChartOrientation;
    };

export type SideSheetData = TableSnapshot | ChartSpec;

export interface SideSheetLabels {
  /** Already translated header title. Default: table = `hop.tableSheet.title`, chart = `hop.sideSheet.chartTitle`. */
  title?: string;
  /** Already translated text of the primary (apply) button. */
  applyLabel?: string;
  /** aria-label of the pane. Default: the title. */
  ariaLabel?: string;
  /** Subtitle of the table setup phase. Default: `hop.tableSheet.setupSubtitle` (mentions inserting into a document). */
  setupSubtitle?: string;
}

export interface SideSheetFeatures {
  merge?: boolean;
  italic?: boolean;
  numberFormats?: boolean;
  autosum?: boolean;
  /** +row / -row / +column / -column buttons. */
  resize?: boolean;
  keypad?: boolean;
  /** Card view toggle (table mode only). */
  cards?: boolean;
  /** Setup phase: "add SUM total row" checkbox. */
  totalRow?: boolean;
  /** Setup phase: "insert blank table" shortcut. */
  quickBlank?: boolean;
}

export interface TablePalette {
  headerBg: string;
  headerText: string;
  totalBg: string;
  /** Optional body look so the sheet previews the target (slide) table. */
  bodyBg?: string;
  stripeBg?: string;
  bodyText?: string;
}

export interface TableModeOptions {
  /** Default: `initialData ? 'editor' : 'setup'`. */
  start?: 'setup' | 'editor';
  defaults?: { rows: number; cols: number; headerRow: boolean; totalRow: boolean };
  /** Raised automatically to fit `initialData`. Default 30 x 15. */
  limits?: { maxRows: number; maxCols: number };
  palette?: TablePalette;
  /** Whether row 0 of `initialData` is a header row (reported back in the result). */
  headerRow?: boolean;
}

export interface ChartModeOptions {
  /** Initial kind when `initialData` is absent. */
  kind?: ChartKind;
  /** Kinds offered by the selector. Default: all six. */
  kinds?: readonly ChartKind[];
  /** Aspect of the live preview (and of PNGs the caller renders from the spec). Default 640 x 380. */
  preview?: { width: number; height: number };
  /** Used categories / series are capped at these numbers. Default 60 / 12; raised to fit `initialData`. */
  limits?: { maxCategories: number; maxSeries: number };
  palette?: readonly string[];
  orientation?: ChartOrientation;
}

export interface SideSheetControllerOptions {
  container: HTMLElement;
  /** Prefix of every inner id (`${idPrefix}-formula-input`, ...) so instances never collide. */
  idPrefix: string;
  /** id of the pane element. Default `${idPrefix}-pane`. */
  paneId?: string;
  mode: SideSheetMode;
  /**
   * Called by the primary button. `false` (or a throw / rejection) keeps the pane open with a message, so the
   * user's data is never lost; anything else closes the pane.
   */
  onApply(result: SideSheetResult): boolean | void | Promise<boolean | void>;
  onClose?(reason: SideSheetCloseReason): void;
  /** TableSnapshot (table mode) or ChartSpec (chart mode). Cell texts are loaded as plain values. */
  initialData?: SideSheetData;
  labels?: SideSheetLabels;
  features?: SideSheetFeatures;
  table?: TableModeOptions;
  chart?: ChartModeOptions;
  /** Initial active cell. */
  focus?: { row: number; col: number };
  /** Also set the legacy `data-table-sheet-open` attribute on the container and this element (document instance). */
  legacyOpenAttrRoot?: HTMLElement | null;
}

export interface SideSheetController {
  readonly element: HTMLElement;
  readonly mode: SideSheetMode;
  isOpen(): boolean;
  /** Reload the sheet in place (retarget to another table/chart). Throws on a mode mismatch. */
  setInitialData(data: SideSheetData, opts?: { focus?: { row: number; col: number } }): void;
  /** Commits any in-progress cell edit and returns a fresh result. Does not close. */
  getResult(): SideSheetResult;
  /** Chart mode: validation messages of the current data (empty = fine). */
  getIssues(): ChartIssue[];
  focus(): void;
  /** Same as pressing the primary button. Resolves true when the pane closed. */
  apply(): Promise<boolean>;
  setCardsView(open: boolean): void;
  isCardsView(): boolean;
  /** Chart mode setters used by tests / commands; no-ops in table mode. */
  setChartKind(kind: ChartKind): void;
  setChartOrientation(orientation: ChartOrientation): void;
  /** Runs a pending debounced preview update now. */
  flushPreview(): void;
  close(reason?: SideSheetCloseReason): void;
  destroy(): void;
}

/** One breakpoint for pane layout, resizer, auto keypad and auto cards view. */
export const SIDE_SHEET_COMPACT_MAX_WIDTH = 760;
