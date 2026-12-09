import { t } from '../../hop-i18n';
import { chartTruncatedMessage } from '../../host/chart-truncation-notice';
import type { TransferResult, WorkspaceTransferKind } from '../../host/workspace-transfer';
import { resolveDataRegion } from '../engine/data-region';
import { SLIDE_TABLE_MAX_COLS, SLIDE_TABLE_MAX_ROWS } from '../engine/size-caps';
import { buildSheetRangeSnapshot } from '../table-insert';
import { buildChartTransfer, toHubChartTransfer } from '../transfer/chart-transfer';
import { getSheetTableForTransfer, type TableTransferOptions } from '../transfer/table-transfer';
import type { SheetTransferTable } from '../transfer/types';
import { selectionInfo, type SheetHostContext } from './sheet-host-context';
import type { SheetChartTransferInfo } from './sheet-host-types';

// A slide table stays readable up to roughly this size (engine/size-caps.ts); the sheet keeps the rest.
export { SLIDE_TABLE_MAX_COLS, SLIDE_TABLE_MAX_ROWS };

export interface TransferActions {
  /** Existing "insert table into document" button: the table around the selection as a doc table. */
  insertTableIntoDocument(): void;
  sendTableToSlide(): Promise<boolean>;
  sendChartToSlide(): Promise<boolean>;
  sendChartToDocument(): Promise<boolean>;
  getTransferTable(opts?: TableTransferOptions): SheetTransferTable | null;
  getTransferChart(opts?: { preferSelected?: boolean }): SheetChartTransferInfo | null;
}

type Target = 'slide' | 'doc';

/**
 * Explains a failed hand-over with exactly one toast. A receiver that answers `false` ('rejected') has
 * already told the user why (no open document/slide, empty chart ...), so the sender stays quiet then;
 * a missing receiver or a receiver that threw is explained here.
 */
export function reportFailure(ctx: Pick<SheetHostContext, 'toast'>, result: TransferResult, target: Target): boolean {
  if (result.ok) return true;
  if (result.reason === 'rejected') return false;
  if (result.reason === 'no-receiver') {
    ctx.toast(t(target === 'slide' ? 'hop.sheetSend.noReceiverSlide' : 'hop.sheetSend.noReceiverDoc'));
  } else {
    ctx.toast(t('hop.sheetSend.sendFailed'));
  }
  return false;
}

export function createTransferActions(ctx: SheetHostContext): TransferActions {
  const getTransferTable: TransferActions['getTransferTable'] = (opts) => {
    const sel = selectionInfo(ctx);
    return getSheetTableForTransfer(ctx.state.workbook, { sheetIndex: sel.sheetIndex, range: sel.range }, opts);
  };

  const getTransferChart: TransferActions['getTransferChart'] = (opts) => {
    const sel = selectionInfo(ctx);
    return buildChartTransfer({
      workbook: ctx.state.workbook,
      sheetIndex: sel.sheetIndex,
      selection: sel.range,
      selectedChartId: opts?.preferSelected === false ? null : ctx.state.selectedChartId,
      adHocType: ctx.state.chartKind,
    });
  };

  const sendChart = async (kind: Extract<WorkspaceTransferKind, 'slide.chart' | 'doc.chart'>): Promise<boolean> => {
    const info = getTransferChart({ preferSelected: true });
    if (!info) {
      ctx.toast(t('hop.sheetSend.noChart'));
      return false;
    }
    const result = await ctx.hub().send(kind, toHubChartTransfer(info));
    const sent = reportFailure(ctx, result, kind === 'slide.chart' ? 'slide' : 'doc');
    if (sent && info.truncated) ctx.toast(chartTruncatedMessage(info.truncated));
    return sent;
  };

  return {
    getTransferTable,
    getTransferChart,
    insertTableIntoDocument() {
      const sel = selectionInfo(ctx);
      const sheet = ctx.sheet();
      const range = resolveDataRegion(sheet, sel.range);
      const snapshot = buildSheetRangeSnapshot(ctx.state.workbook, sel.sheetIndex, range);
      const lines = snapshot.cells.map((row) => row.map((cell) => cell.text));
      if (!lines.some((row) => row.some((text) => text !== ''))) {
        ctx.toast(t('hop.sheetSend.noTable'));
        return;
      }
      void ctx.options.onInsertTableIntoDocument({
        title: sheet.name,
        headers: lines[0] ?? [],
        rows: lines.slice(1),
        snapshot,
      });
    },
    async sendTableToSlide() {
      const table = getTransferTable({ maxRows: SLIDE_TABLE_MAX_ROWS, maxCols: SLIDE_TABLE_MAX_COLS });
      if (!table) {
        ctx.toast(t('hop.sheetSend.noTable'));
        return false;
      }
      const sent = reportFailure(ctx, await ctx.hub().send('slide.table', table.snapshot), 'slide');
      const cut = table.snapshot.truncated;
      if (sent && cut && (cut.rows > 0 || cut.cols > 0)) {
        ctx.toast(t('hop.sheetSend.tableTruncated', { rows: String(table.snapshot.rows), cols: String(table.snapshot.cols) }));
      }
      return sent;
    },
    sendChartToSlide: () => sendChart('slide.chart'),
    sendChartToDocument: () => sendChart('doc.chart'),
  };
}
