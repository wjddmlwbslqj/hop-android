import type { ChartType } from '../engine/workbook-model';
import { isSheetCommandId, type SheetCommandId } from '../sheet-command-ids';
import type { DataActions } from './sheet-data-actions';
import type { EditActions } from './sheet-edit-actions';
import type { FileActions } from './sheet-file-actions';
import type { SheetHostContext } from './sheet-host-context';
import type { SheetRibbonCallbacks } from './sheet-ribbon-types';
import type { ToolActions } from './sheet-tools-actions';
import type { TransferActions } from './sheet-transfer';

/** The action groups every command surface (ribbon, keyboard, Tell Me, hub) is wired to. */
export interface SheetActionSet {
  edit: EditActions;
  data: DataActions;
  file: FileActions;
  transfer: TransferActions;
  tools: ToolActions;
}

/** Dark / focus mode flip through the view-mode part (it owns the attributes and the exit button). */
function toggleViewMode(ctx: SheetHostContext, mode: 'dark' | 'focus'): void {
  const view = ctx.parts.viewModes;
  if (!view) return;
  if (mode === 'dark') view.setDark(!view.isDark());
  else view.setFocus(!view.isFocus());
}

function toggleFind(ctx: SheetHostContext, replace: boolean): void {
  const find = ctx.parts.find;
  if (!find) return;
  // The ribbon button closes the bar when it is already showing the same mode.
  if (find.isOpen() && find.element.classList.contains('has-replace') === replace) find.close();
  else find.open({ replace });
}

/** The ribbon button reads, and stops a reading that is already going (same as the menu command). */
function toggleReadAloud(ctx: SheetHostContext): void {
  const insights = ctx.parts.insights?.controller;
  if (!insights) return;
  if (insights.getReadAloudState().visible) insights.stopReadAloud();
  else insights.startReadAloud();
}

export function createRibbonCallbacks(ctx: SheetHostContext, a: SheetActionSet): SheetRibbonCallbacks {
  const { edit, data, file, transfer, tools } = a;
  return {
    onUndo: edit.undo,
    onRedo: edit.redo,
    onCopy: data.copy,
    onCut: data.cut,
    onPaste: data.paste,
    onToggleStyle: data.toggleStyle,
    onSetStyle: data.setStyle,
    onApplyAllBorders: data.applyAllBorders,
    onToggleMerge: data.toggleMerge,
    onClear: data.clear,
    onInsertChart: data.insertChart,
    onInsertRow: data.insertRow,
    onDeleteRow: data.deleteRow,
    onInsertCol: data.insertCol,
    onDeleteCol: data.deleteCol,
    onEditNote: data.editNote,
    onAutoSum: edit.autoSum,
    onInsertFunction: data.insertFunction,
    onToggleShowFormulas: data.toggleShowFormulas,
    onSort: data.sort,
    onToggleFilter: data.toggleFilter,
    onApplyConditional: data.applyConditional,
    onToggleFind: () => toggleFind(ctx, false),
    onToggleReplace: () => toggleFind(ctx, true),
    onFreeze: data.freeze,
    onToggleGridlines: data.toggleGridlines,
    onToggleCards: () => ctx.parts.cards?.toggle(),
    onLoadSample: data.loadSample,
    onOpenFile: () => ctx.options.onOpenFilePicker(),
    onExportXlsx: () => void file.exportXlsx(),
    onExportCsv: () => file.exportCsv(),
    onExportCsvBom: () => file.exportCsv({ bom: true }),
    onConvertFormat: () => void file.convertFormat(),
    onInsertTableIntoDoc: transfer.insertTableIntoDocument,
    onSendTableToSlide: () => void transfer.sendTableToSlide(),
    onSendChartToSlide: () => void transfer.sendChartToSlide(),
    onSendChartToDoc: () => void transfer.sendChartToDocument(),
    onChartKindChange: (type: ChartType) => {
      ctx.state.chartKind = type;
    },
    onExitToDocs: () => ctx.options.onExitToDocuments(),
    onToggleDarkMode: () => toggleViewMode(ctx, 'dark'),
    onToggleFocusMode: () => toggleViewMode(ctx, 'focus'),
    onPrint: (scope) => void tools.print(scope),
    onStats: () => ctx.parts.insights?.controller.openStats(),
    onReadAloud: () => toggleReadAloud(ctx),
  };
}

function openFind(ctx: SheetHostContext, replace: boolean): void {
  ctx.parts.find?.open({ replace });
}

/** `sheet:*` command ids to their action. Order and coverage mirror `SHEET_COMMAND_IDS`. */
function buildCommandTable(ctx: SheetHostContext, a: SheetActionSet): Record<SheetCommandId, () => void> {
  const { edit, data, file, transfer, tools } = a;
  return {
    'sheet:find': () => openFind(ctx, false),
    'sheet:replace': () => openFind(ctx, true),
    'sheet:send-table-to-slide': () => void transfer.sendTableToSlide(),
    'sheet:send-chart-to-slide': () => void transfer.sendChartToSlide(),
    'sheet:send-chart-to-doc': () => void transfer.sendChartToDocument(),
    'sheet:send-table-to-doc': transfer.insertTableIntoDocument,
    'sheet:save-xlsx': () => void file.exportXlsx(),
    'sheet:save-csv': () => file.exportCsv(),
    'sheet:convert-format': () => void file.convertFormat(),
    'sheet:undo': edit.undo,
    'sheet:redo': edit.redo,
    'sheet:sort-asc': () => data.sort(true),
    'sheet:sort-desc': () => data.sort(false),
    'sheet:filter': data.toggleFilter,
    'sheet:freeze-top': () => data.freeze('topRow'),
    'sheet:freeze-col': () => data.freeze('firstCol'),
    'sheet:freeze-selection': () => data.freeze('selection'),
    'sheet:unfreeze': () => data.freeze('none'),
    'sheet:chart-column': () => data.insertChart('column'),
    'sheet:chart-bar': () => data.insertChart('bar'),
    'sheet:chart-line': () => data.insertChart('line'),
    'sheet:chart-area': () => data.insertChart('area'),
    'sheet:chart-pie': () => data.insertChart('pie'),
    'sheet:chart-doughnut': () => data.insertChart('doughnut'),
    'sheet:autosum': edit.autoSum,
    'sheet:cards-view': () => ctx.parts.cards?.toggle(),
    'sheet:gridlines': data.toggleGridlines,
    'sheet:show-formulas': data.toggleShowFormulas,
    'sheet:add-sheet': edit.addSheet,
    'sheet:merge': data.toggleMerge,
    'sheet:insert-row': data.insertRow,
    'sheet:delete-row': data.deleteRow,
    'sheet:insert-col': data.insertCol,
    'sheet:delete-col': data.deleteCol,
    'sheet:print': () => void tools.print('sheet'),
    'sheet:print-selection': () => void tools.print('selection'),
    'sheet:dark-mode': () => toggleViewMode(ctx, 'dark'),
    'sheet:focus-mode': () => toggleViewMode(ctx, 'focus'),
    'sheet:stats': () => ctx.parts.insights?.controller.openStats(),
    'sheet:read-aloud': () => void ctx.parts.insights?.controller.startReadAloud(),
    'sheet:stop-read-aloud': () => ctx.parts.insights?.controller.stopReadAloud(),
  };
}

/** Returns a runner for `SheetHostController.runCommand`: false for an id the sheet does not know. */
export function createCommandRunner(ctx: SheetHostContext, a: SheetActionSet): (id: string) => boolean {
  const table = buildCommandTable(ctx, a);
  return (id) => {
    if (!isSheetCommandId(id)) return false;
    // Tell Me can be opened from the cell editor: the pending text lands in its cell before any command acts on the data
    if (ctx.state.editing) a.edit.commitActiveEdit(0, 0);
    table[id]();
    return true;
  };
}
