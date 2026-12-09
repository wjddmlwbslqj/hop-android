/** Internal contract between the controller (shell + lifecycle) and the mode bodies (table / chart). */
import type { ChartKind } from '../../charts/chart-spec';
import { detectDesktopPlatform } from '../../core/platform';
import type { ChartIssue } from './chart-data';
import type { ShellHeaderState } from './shell';
import type { ChartOrientation, SideSheetData, SideSheetFeatures, SideSheetResult } from './types';
import { SIDE_SHEET_COMPACT_MAX_WIDTH } from './types';

export interface ChartBodyApi {
  issues(): ChartIssue[];
  setKind(kind: ChartKind): void;
  setOrientation(orientation: ChartOrientation): void;
  /** Runs a pending debounced preview update now. */
  flushPreview(): void;
}

export interface SessionBody {
  readonly element: HTMLElement;
  /** Called once the element is attached to the document (grid measurement needs layout). */
  mounted(): void;
  header(): ShellHeaderState;
  /** Commits a pending cell edit and returns the current result. */
  getResult(): SideSheetResult;
  setInitialData(data: SideSheetData, opts?: { focus?: { row: number; col: number } }): void;
  /** Message explaining why apply is not possible right now, else null. */
  blockedReason(): string | null;
  focus(): void;
  setCards(open: boolean): void;
  isCards(): boolean;
  destroy(): void;
  /** Table mode: back to the size setup. */
  back?(): void;
  chart?: ChartBodyApi;
}

export interface BodyContext {
  idPrefix: string;
  features: Required<SideSheetFeatures>;
  /** The body changed something the header shows (size badge, enabled state). */
  onHeaderChange(): void;
  /** Table setup "insert blank table": apply the given result right away. */
  applyResult(result: SideSheetResult): void;
  /** Informational message in the pane's status line (for example "pasted data was cut off"). */
  notify(text: string): void;
}

/** Phones, narrow windows and Android WebView: compact layout, keypad on, card view for wide tables. */
export function isCompactViewport(): boolean {
  if (detectDesktopPlatform() === 'android') return true;
  return typeof window !== 'undefined' && window.innerWidth <= SIDE_SHEET_COMPACT_MAX_WIDTH;
}

export function resolveFeatures(mode: 'table' | 'chart', features: SideSheetFeatures | undefined): Required<SideSheetFeatures> {
  const table = mode === 'table';
  return {
    merge: features?.merge ?? table,
    italic: features?.italic ?? table,
    numberFormats: features?.numberFormats ?? true,
    autosum: features?.autosum ?? true,
    resize: features?.resize ?? true,
    keypad: features?.keypad ?? true,
    cards: features?.cards ?? table,
    totalRow: features?.totalRow ?? true,
    quickBlank: features?.quickBlank ?? true,
  };
}
