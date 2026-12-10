import type { SampleWorkbookId } from '../engine/sample-workbooks';
import type { CellStyle, ChartType } from '../engine/workbook-model';
import type { SheetPrintScope, SheetViewModeState } from './sheet-host-types';

export type GridRibbonTabId = 'home' | 'insert' | 'formulas' | 'data' | 'view';

export interface SheetRibbonCallbacks {
  onUndo(): void;
  onRedo(): void;
  onCopy(): void;
  onCut(): void;
  onPaste(): void;
  onToggleStyle(prop: 'bold' | 'italic' | 'underline' | 'strikethrough' | 'wrap'): void;
  onSetStyle(patch: Partial<CellStyle>): void;
  onApplyAllBorders(): void;
  onToggleMerge(): void;
  onClear(mode: 'all' | 'contents' | 'formats'): void;
  onInsertChart(type: ChartType): void;
  onInsertRow(): void;
  onDeleteRow(): void;
  onInsertCol(): void;
  onDeleteCol(): void;
  onEditNote(): void;
  onAutoSum(): void;
  onInsertFunction(fnName: string): void;
  onToggleShowFormulas(): void;
  onSort(asc: boolean): void;
  onToggleFilter(): void;
  onApplyConditional(kind: 'colorScale' | 'dataBar' | 'clear'): void;
  onToggleFind(): void;
  onToggleReplace(): void;
  onFreeze(mode: 'topRow' | 'firstCol' | 'selection' | 'none'): void;
  onToggleGridlines(): void;
  onToggleCards(): void;
  onLoadSample(id: SampleWorkbookId): void;
  onOpenFile(): void;
  onExportXlsx(): void;
  onExportCsv(): void;
  onExportCsvBom(): void;
  onConvertFormat(): void;
  onInsertTableIntoDoc(): void;
  onSendTableToSlide(): void;
  onSendChartToSlide(): void;
  onSendChartToDoc(): void;
  /** The chart kind chooser of the "Send" group changed. */
  onChartKindChange(type: ChartType): void;
  onExitToDocs(): void;
  onToggleDarkMode(): void;
  onToggleFocusMode(): void;
  onPrint(scope: SheetPrintScope): void;
  onStats(): void;
  onReadAloud(): void;
}

export interface SheetRibbonSyncState {
  canUndo?: boolean;
  canRedo?: boolean;
  showFormulas?: boolean;
  chartKind?: ChartType;
  /** Extension the format conversion pill saves to. */
  conversionTarget?: 'xls' | 'xlsx';
}

export interface SheetRibbonController {
  element: HTMLElement;
  syncSelectionStyle(style?: CellStyle, state?: SheetRibbonSyncState): void;
  /** Pressed state of the dark / focus mode buttons. */
  syncViewModes(state: SheetViewModeState): void;
  destroy(): void;
}

/** Shared button/group builders so panel files stay small. */
export interface RibbonKit {
  mkBtn(label: string, title: string, onClick: () => void, actionId?: string): HTMLButtonElement;
  mkGroup(items: HTMLElement[]): HTMLElement;
}
