import { autoFillRange } from '../engine/data-ops';
import { buildRenderChartSpec } from '../transfer/chart-transfer';
import type { ChartSpec } from '../engine/workbook-model';
import type { ChartSendTarget } from './sheet-charts';
import type { DataActions } from './sheet-data-actions';
import type { EditActions } from './sheet-edit-actions';
import type { GridViewportCallbacks } from './sheet-grid';
import type { SheetHostContext } from './sheet-host-context';
import { createKeyHandler } from './sheet-key-commands';
import { isSheetDark } from './sheet-view-modes';
import type { TransferActions } from './sheet-transfer';

/** Chart object edits shared by the chart cards and the Delete key. Every change is one undo step. */
export interface ChartOps {
  mutate(chartId: string, change: (chart: ChartSpec) => ChartSpec): void;
  remove(chartId: string): void;
}

export function createChartOps(ctx: SheetHostContext): ChartOps {
  return {
    mutate(chartId, change) {
      ctx.commitHistory();
      const sheet = ctx.sheet();
      sheet.charts = sheet.charts.map((chart) => (chart.id === chartId ? change(chart) : chart));
      ctx.sync(false);
    },
    remove(chartId) {
      ctx.commitHistory();
      const sheet = ctx.sheet();
      sheet.charts = sheet.charts.filter((chart) => chart.id !== chartId);
      if (ctx.state.selectedChartId === chartId) ctx.state.selectedChartId = null;
      ctx.sync(false);
    },
  };
}

function createChartHooks(ctx: SheetHostContext, transfer: TransferActions): NonNullable<GridViewportCallbacks['chartHooks']> {
  const { state } = ctx;
  return {
    getChartSpec: (chart) => buildRenderChartSpec(state.workbook, state.workbook.activeSheetIndex, chart),
    getSelectedChartId: () => state.selectedChartId,
    onSelectChart: (chartId) => {
      state.selectedChartId = chartId;
      ctx.emitChange('selection');
    },
    onSendChart: (chartId: string, target: ChartSendTarget) => {
      state.selectedChartId = chartId;
      void (target === 'slide' ? transfer.sendChartToSlide() : transfer.sendChartToDocument());
    },
  };
}

/** Everything the grid asks of the host: selection, editing, drag-fill, resizing, keys and charts. */
export function createGridCallbacks(
  ctx: SheetHostContext,
  edit: EditActions,
  data: DataActions,
  transfer: TransferActions,
): GridViewportCallbacks {
  const { state } = ctx;
  const charts = createChartOps(ctx);
  return {
    idPrefix: 'hop-sh',
    getSheet: () => ctx.sheet(),
    getSheetName: () => ctx.sheet().name,
    getShowFormulas: () => state.showFormulas,
    getZoom: () => state.zoom,
    getActiveCell: () => state.active,
    getSelection: () => ctx.currentRange(),
    isEditing: () => state.editing,
    getEditText: () => state.editText,
    onSelect: (active, anchor) => {
      state.active = active;
      state.anchor = anchor;
      state.selectedChartId = null;
      ctx.sync(false);
    },
    onStartEdit: (row, col, initialText) => {
      state.active = { row, col };
      state.anchor = { row, col };
      state.selectedChartId = null;
      edit.beginEdit(initialText);
    },
    onEditInput: (text) => {
      state.editText = text;
      ctx.parts.formulaBar?.mirrorEditText(text);
    },
    onCommitEdit: (moveRow, moveCol) => edit.commitActiveEdit(moveRow, moveCol),
    onCancelEdit: edit.cancelEdit,
    onAutoFill: (source, target) => {
      ctx.commitHistory();
      autoFillRange(ctx.sheet(), source, target);
      state.anchor = { row: target.endRow, col: target.endCol };
      ctx.sync(false);
    },
    onResizeCol: (col, width) => {
      ctx.sheet().colWidths[col] = width;
      ctx.touch();
      ctx.sync(false);
    },
    onResizeRow: (row, height) => {
      ctx.sheet().rowHeights[row] = height;
      ctx.touch();
      ctx.sync(false);
    },
    onFilterColumnChange: (col, allowed) => {
      const filter = ctx.sheet().filter;
      if (!filter) return;
      if (allowed === null) delete filter.columns[col];
      else filter.columns[col] = allowed;
      ctx.touch();
      ctx.sync(false);
    },
    onKeyCommand: createKeyHandler(ctx, edit, data, charts),
    onMutateChart: charts.mutate,
    onDeleteChart: charts.remove,
    chartHooks: createChartHooks(ctx, transfer),
    getFindHits: () => ctx.parts.find?.getHitKeys(state.workbook.activeSheetIndex) ?? null,
    isDarkMode: () => isSheetDark(ctx),
    isSpeakingCell: (row, col) => ctx.parts.insights?.isSpeakingCell(row, col) ?? false,
  };
}
