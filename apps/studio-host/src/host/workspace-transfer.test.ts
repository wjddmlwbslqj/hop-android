import { describe, expect, it, vi } from 'vitest';
import {
  WORKSPACE_TRANSFER_KINDS,
  clampTableSnapshot,
  createWorkspaceTransferHub,
  isTableSnapshot,
  tableSnapshotFromSheet,
  workspaceTransferHub,
  type ChartTransfer,
  type TableSnapshot,
} from './workspace-transfer';

const table: TableSnapshot = {
  rows: 2,
  cols: 2,
  cells: [
    [{ text: '항목', bold: true, bg: '#EEEEEE' }, { text: '값', align: 'right' }],
    [{ text: 'A' }, { text: '1,200', color: '#FF0000', align: 'right' }],
  ],
};

const chart: ChartTransfer = {
  spec: { kind: 'column', title: '매출', categories: ['1분기', '2분기'], series: [{ name: '실적', values: [3, 4] }] },
  sourceLabel: 'Sheet1',
};

describe('WorkspaceTransferHub.send', () => {
  it('delivers a payload to the registered receiver', async () => {
    const hub = createWorkspaceTransferHub();
    const receiver = vi.fn();
    hub.registerReceiver('slide.table', receiver);
    await expect(hub.send('slide.table', table)).resolves.toEqual({ ok: true });
    expect(receiver).toHaveBeenCalledWith(table);
  });

  it('covers every transfer kind with the right payload type', async () => {
    const hub = createWorkspaceTransferHub();
    const seen: string[] = [];
    for (const kind of WORKSPACE_TRANSFER_KINDS) {
      hub.registerReceiver(kind, () => {
        seen.push(kind);
      });
    }
    await hub.send('slide.table', table);
    await hub.send('slide.chart', chart);
    await hub.send('doc.chart', chart);
    await hub.send('doc.graphic', { png: new Uint8Array([1]), widthPx: 10, heightPx: 5 });
    await hub.send('deck.open', { deck: { title: 'x', slides: [] } as never });
    await hub.send('doc.open-docx', { document: { blocks: [] } as never, fileName: 'x.docx' });
    expect(seen).toEqual(['slide.table', 'slide.chart', 'doc.chart', 'doc.graphic', 'deck.open', 'doc.open-docx']);
    expect(WORKSPACE_TRANSFER_KINDS).toHaveLength(6);
  });

  it('reports no-receiver, rejection and receiver errors without throwing', async () => {
    const hub = createWorkspaceTransferHub();
    await expect(hub.send('doc.chart', chart)).resolves.toEqual({ ok: false, reason: 'no-receiver' });
    hub.registerReceiver('doc.chart', () => false);
    await expect(hub.send('doc.chart', chart)).resolves.toEqual({ ok: false, reason: 'rejected' });
    hub.registerReceiver('slide.chart', async () => false);
    await expect(hub.send('slide.chart', chart)).resolves.toEqual({ ok: false, reason: 'rejected' });
    hub.registerReceiver('slide.table', () => {
      throw new Error('boom');
    });
    await expect(hub.send('slide.table', table)).resolves.toEqual({ ok: false, reason: 'receiver-error' });
    hub.registerReceiver('deck.open', async () => {
      throw new Error('async boom');
    });
    await expect(hub.send('deck.open', { deck: {} as never })).resolves.toEqual({ ok: false, reason: 'receiver-error' });
  });

  it('accepts receivers that return nothing, true or a resolved promise', async () => {
    const hub = createWorkspaceTransferHub();
    hub.registerReceiver('slide.table', () => true);
    await expect(hub.send('slide.table', table)).resolves.toEqual({ ok: true });
    hub.registerReceiver('slide.table', async () => undefined);
    await expect(hub.send('slide.table', table)).resolves.toEqual({ ok: true });
  });

  it('latest registration wins and unregistering restores the previous receiver', async () => {
    const hub = createWorkspaceTransferHub();
    const first = vi.fn();
    const second = vi.fn();
    hub.registerReceiver('slide.table', first);
    const offSecond = hub.registerReceiver('slide.table', second);
    await hub.send('slide.table', table);
    expect(second).toHaveBeenCalledTimes(1);
    expect(first).not.toHaveBeenCalled();
    offSecond();
    offSecond(); // idempotent
    await hub.send('slide.table', table);
    expect(first).toHaveBeenCalledTimes(1);
    expect(hub.hasReceiver('slide.table')).toBe(true);
  });

  it('hasReceiver tracks registrations and clear() drops everything', () => {
    const hub = createWorkspaceTransferHub();
    expect(hub.hasReceiver('doc.graphic')).toBe(false);
    const off = hub.registerReceiver('doc.graphic', () => undefined);
    expect(hub.hasReceiver('doc.graphic')).toBe(true);
    off();
    expect(hub.hasReceiver('doc.graphic')).toBe(false);
    hub.registerReceiver('doc.graphic', () => undefined);
    hub.registerQuery('sheet.requestSelection', () => null);
    hub.clear();
    expect(hub.hasReceiver('doc.graphic')).toBe(false);
    expect(hub.hasQuery('sheet.requestSelection')).toBe(false);
  });

  it('keeps hubs independent from the shared singleton', () => {
    const hub = createWorkspaceTransferHub();
    hub.registerReceiver('slide.table', () => undefined);
    expect(workspaceTransferHub.hasReceiver('slide.table')).toBe(false);
  });
});

describe('WorkspaceTransferHub.query (sheet.requestSelection)', () => {
  it('returns the handler result and forwards the arguments', () => {
    const hub = createWorkspaceTransferHub();
    const handler = vi.fn(() => table);
    hub.registerQuery('sheet.requestSelection', handler);
    expect(hub.query('sheet.requestSelection', { maxRows: 20, maxCols: 8 })).toBe(table);
    expect(handler).toHaveBeenCalledWith({ maxRows: 20, maxCols: 8 });
  });

  it('is null without a handler or when the handler throws', () => {
    const hub = createWorkspaceTransferHub();
    expect(hub.query('sheet.requestSelection')).toBeNull();
    hub.registerQuery('sheet.requestSelection', () => {
      throw new Error('stale workbook');
    });
    expect(hub.query('sheet.requestSelection')).toBeNull();
  });

  it('latest query handler wins and can be unregistered', () => {
    const hub = createWorkspaceTransferHub();
    hub.registerQuery('sheet.requestSelection', () => null);
    const off = hub.registerQuery('sheet.requestSelection', () => table);
    expect(hub.query('sheet.requestSelection')).toBe(table);
    off();
    expect(hub.query('sheet.requestSelection')).toBeNull();
  });
});

describe('table snapshot helpers', () => {
  it('validates rectangular snapshots within grid limits', () => {
    expect(isTableSnapshot(table)).toBe(true);
    expect(isTableSnapshot(null)).toBe(false);
    expect(isTableSnapshot({ ...table, rows: 3 })).toBe(false);
    expect(isTableSnapshot({ ...table, cols: 1 })).toBe(false);
    expect(isTableSnapshot({ rows: 0, cols: 0, cells: [] })).toBe(false);
    expect(isTableSnapshot({ rows: 1, cols: 1, cells: [[{ text: 5 }]] })).toBe(false);
    expect(isTableSnapshot({ rows: 501, cols: 1, cells: Array.from({ length: 501 }, () => [{ text: '' }]) })).toBe(false);
    expect(isTableSnapshot({ rows: 1.5, cols: 1, cells: [[{ text: '' }]] })).toBe(false);
  });

  it('crops to the top-left block without mutating the input', () => {
    const big: TableSnapshot = {
      rows: 3,
      cols: 3,
      cells: [0, 1, 2].map((r) => [0, 1, 2].map((c) => ({ text: `${r}${c}` }))),
    };
    const cropped = clampTableSnapshot(big, { maxRows: 2, maxCols: 1 });
    expect(cropped).toEqual({ rows: 2, cols: 1, cells: [[{ text: '00' }], [{ text: '10' }]] });
    expect(big.rows).toBe(3);
    expect(clampTableSnapshot(big)).toBe(big);
    expect(clampTableSnapshot(big, { maxRows: 99, maxCols: 99 })).toBe(big);
    expect(clampTableSnapshot(big, { maxRows: 0, maxCols: 0 }).rows).toBe(1);
  });

  it('turns a sheet snapshot into the transfer shape keeping only text, bg, color, bold and alignment', () => {
    const converted = tableSnapshotFromSheet({
      rows: 1,
      cols: 3,
      cells: [[
        { text: '합계', bold: true, bg: '#FFF2CC', color: '#C00000', hAlign: 'center' },
        { text: '=SUM(A1:A3)', bold: false },
        { text: '', italic: true, fontSizePt: 14 } as never,
      ]],
    });
    expect(converted.cells[0]).toEqual([
      { text: '합계', bold: true, bg: '#FFF2CC', color: '#C00000', align: 'center' },
      { text: '=SUM(A1:A3)' },
      { text: '' },
    ]);
  });
});
