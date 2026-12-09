/**
 * Sheet side of the cross-workspace bridges: answers `sheet.requestSelection` on the transfer hub
 * (the table around the REAL selection, auto-expanded, title rows skipped) and keeps the legacy
 * `getActiveSheetTable()` shape alive for the slide host until it asks the hub itself.
 */
import type { SheetHostController } from '../../spreadsheet/ui/sheet-host-types';
import { snapshotToStringRows } from '../../spreadsheet/transfer/table-transfer';
import { toHubChartTransfer } from '../../spreadsheet/transfer/chart-transfer';
import type { SheetTransferTable } from '../../spreadsheet/transfer/types';
import { workspaceTransferHub, type SheetSelectionQuery, type WorkspaceTransferHub } from '../workspace-transfer';

/** A slide table stays readable up to roughly this size (shared with "send table to slide"). */
export const LEGACY_SHEET_TABLE_MAX_ROWS = 14;
export const LEGACY_SHEET_TABLE_MAX_COLS = 8;

export interface LegacySheetTable {
  headers: string[];
  rows: string[][];
}

export type SheetBridgeHost = Pick<SheetHostController, 'getTransferTable'> & Partial<Pick<SheetHostController, 'getTransferChart'>>;

export interface SheetBridgeDeps {
  /** Lazy: the sheet host is created after the bridge is wired. */
  getSheetHost(): SheetBridgeHost | null;
  hub?: WorkspaceTransferHub;
}

export interface SheetBridge {
  /** `{headers, rows}` of the table around the selection, or null. First snapshot row = headers. */
  getActiveSheetTable(): LegacySheetTable | null;
  dispose(): void;
}

/** Pure: transfer table to the legacy `{headers, rows}` shape (first row is the header row). */
export function toLegacySheetTable(table: SheetTransferTable | null): LegacySheetTable | null {
  if (!table) return null;
  const [headers, ...rows] = snapshotToStringRows(table.snapshot);
  if (!headers || headers.length === 0) return null;
  return { headers, rows };
}

function limitsOf(query: SheetSelectionQuery | undefined): { maxRows?: number; maxCols?: number } {
  return {
    ...(query?.maxRows ? { maxRows: query.maxRows } : {}),
    ...(query?.maxCols ? { maxCols: query.maxCols } : {}),
  };
}

export function mountSheetBridge(deps: SheetBridgeDeps): SheetBridge {
  const hub = deps.hub ?? workspaceTransferHub;
  const stop = hub.registerQuery('sheet.requestSelection', (query) => {
    const table = deps.getSheetHost()?.getTransferTable(limitsOf(query));
    return table?.snapshot ?? null;
  });
  const stopChart = hub.registerQuery('sheet.requestChart', () => {
    const info = deps.getSheetHost()?.getTransferChart?.({ preferSelected: true });
    return info ? toHubChartTransfer(info) : null;
  });
  return {
    getActiveSheetTable() {
      const table = deps.getSheetHost()?.getTransferTable({
        maxRows: LEGACY_SHEET_TABLE_MAX_ROWS,
        maxCols: LEGACY_SHEET_TABLE_MAX_COLS,
      });
      return toLegacySheetTable(table ?? null);
    },
    dispose() {
      stop();
      stopChart();
    },
  };
}
