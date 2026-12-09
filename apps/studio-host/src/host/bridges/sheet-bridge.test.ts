import { describe, expect, it, vi } from 'vitest';
import { createSampleWorkbook } from '../../spreadsheet/engine/sample-workbooks';
import { getSheetTableForTransfer, type TableTransferOptions } from '../../spreadsheet/transfer/table-transfer';
import type { SheetTransferTable } from '../../spreadsheet/transfer/types';
import { createWorkspaceTransferHub } from '../workspace-transfer';
import {
  LEGACY_SHEET_TABLE_MAX_COLS,
  LEGACY_SHEET_TABLE_MAX_ROWS,
  mountSheetBridge,
  toLegacySheetTable,
  type SheetBridgeHost,
} from './sheet-bridge';

function salesTable(opts?: TableTransferOptions): SheetTransferTable | null {
  const workbook = createSampleWorkbook('sales', 'en');
  // One cell inside the table: the transfer expands it to the whole table.
  return getSheetTableForTransfer(workbook, { range: { startRow: 2, endRow: 2, startCol: 1, endCol: 1 } }, opts);
}

describe('toLegacySheetTable', () => {
  it('maps null to null', () => {
    expect(toLegacySheetTable(null)).toBeNull();
  });

  it('uses the first snapshot row as headers and keeps the display text', () => {
    const table = salesTable();
    expect(table).not.toBeNull();
    const legacy = toLegacySheetTable(table);
    expect(legacy).not.toBeNull();
    expect(legacy!.headers.length).toBe(table!.snapshot.cols);
    expect(legacy!.rows.length).toBe(table!.snapshot.rows - 1);
    expect(legacy!.rows.every((row) => row.length === legacy!.headers.length)).toBe(true);
  });
});

describe('mountSheetBridge', () => {
  it('answers sheet.requestSelection from the sheet host and forwards the limits', () => {
    const hub = createWorkspaceTransferHub();
    const getTransferTable = vi.fn((opts?: TableTransferOptions) => salesTable(opts));
    const host: SheetBridgeHost = { getTransferTable };
    mountSheetBridge({ getSheetHost: () => host, hub });

    const snapshot = hub.query('sheet.requestSelection', { maxRows: 3, maxCols: 2 });
    expect(snapshot).not.toBeNull();
    expect(snapshot!.rows).toBeLessThanOrEqual(3);
    expect(snapshot!.cols).toBeLessThanOrEqual(2);
    expect(getTransferTable).toHaveBeenCalledWith({ maxRows: 3, maxCols: 2 });
  });

  it('does not pass limits that were not asked for', () => {
    const hub = createWorkspaceTransferHub();
    const getTransferTable = vi.fn((opts?: TableTransferOptions) => salesTable(opts));
    mountSheetBridge({ getSheetHost: () => ({ getTransferTable }), hub });
    hub.query('sheet.requestSelection');
    expect(getTransferTable).toHaveBeenCalledWith({});
  });

  it('answers null while the sheet host does not exist yet', () => {
    const hub = createWorkspaceTransferHub();
    const bridge = mountSheetBridge({ getSheetHost: () => null, hub });
    expect(hub.hasQuery('sheet.requestSelection')).toBe(true);
    expect(hub.query('sheet.requestSelection')).toBeNull();
    expect(bridge.getActiveSheetTable()).toBeNull();
  });

  it('keeps the legacy table small enough for a slide and unregisters on dispose', () => {
    const hub = createWorkspaceTransferHub();
    const getTransferTable = vi.fn((opts?: TableTransferOptions) => salesTable(opts));
    const bridge = mountSheetBridge({ getSheetHost: () => ({ getTransferTable }), hub });

    const legacy = bridge.getActiveSheetTable();
    expect(getTransferTable).toHaveBeenCalledWith({ maxRows: LEGACY_SHEET_TABLE_MAX_ROWS, maxCols: LEGACY_SHEET_TABLE_MAX_COLS });
    expect(legacy).not.toBeNull();
    expect(legacy!.headers.length).toBeLessThanOrEqual(LEGACY_SHEET_TABLE_MAX_COLS);
    expect(legacy!.rows.length).toBeLessThan(LEGACY_SHEET_TABLE_MAX_ROWS);

    bridge.dispose();
    expect(hub.hasQuery('sheet.requestSelection')).toBe(false);
  });
});

describe('mountSheetBridge sheet.requestChart', () => {
  const info = {
    spec: { kind: 'doughnut' as const, title: 'Mix', categories: ['a', 'b'], series: [{ name: 's', values: [1, 2] }], legend: false },
    sourceLabel: 'Sheet1 (A1:B3)',
    adHoc: true,
  };

  it('answers with the hub shape of the chart the sheet would send, preferring the selected chart', () => {
    const hub = createWorkspaceTransferHub();
    const getTransferChart = vi.fn(() => info);
    mountSheetBridge({ getSheetHost: () => ({ getTransferTable: () => null, getTransferChart }), hub });
    const transfer = hub.query('sheet.requestChart');
    expect(getTransferChart).toHaveBeenCalledWith({ preferSelected: true });
    expect(transfer?.spec.kind).toBe('doughnut');
    expect(transfer?.spec.showLegend).toBe(false);
    expect(transfer?.sourceLabel).toBe('Sheet1 (A1:B3)');
  });

  it('answers null when there is no chart, no host, or a host without chart support', () => {
    const hub = createWorkspaceTransferHub();
    let host: SheetBridgeHost | null = { getTransferTable: () => null, getTransferChart: () => null };
    mountSheetBridge({ getSheetHost: () => host, hub });
    expect(hub.query('sheet.requestChart')).toBeNull();
    host = { getTransferTable: () => null };
    expect(hub.query('sheet.requestChart')).toBeNull();
    host = null;
    expect(hub.query('sheet.requestChart')).toBeNull();
  });

  it('is removed with the bridge, together with the selection query', () => {
    const hub = createWorkspaceTransferHub();
    const bridge = mountSheetBridge({ getSheetHost: () => null, hub });
    expect(hub.hasQuery('sheet.requestChart')).toBe(true);
    bridge.dispose();
    expect(hub.hasQuery('sheet.requestChart')).toBe(false);
    expect(hub.hasQuery('sheet.requestSelection')).toBe(false);
  });
});
