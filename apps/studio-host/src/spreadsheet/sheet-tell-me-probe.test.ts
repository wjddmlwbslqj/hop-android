import { describe, expect, it, vi } from 'vitest';
import type { ActionNeed } from '../host/wordcraft/tell-me-modes';
import { createSheetProbe, type SheetProbeHost } from './sheet-tell-me-probe';
import { sheetFromRows, workbookOf } from './test-support/grid-fixtures';

type Transfer = ReturnType<SheetProbeHost['getTransferTable']>;
type ChartTransfer = ReturnType<SheetProbeHost['getTransferChart']>;

function hostFor(rows: (string | number)[][], selection = { startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, overrides: Partial<SheetProbeHost> = {}): SheetProbeHost {
  const workbook = workbookOf(sheetFromRows(rows));
  return {
    getWorkbook: () => workbook,
    getSelection: () => ({ sheetIndex: 0, range: selection, active: { row: selection.startRow, col: selection.startCol } }),
    getTransferTable: () => ({ rows: rows.length }) as unknown as Transfer,
    getTransferChart: () => null as ChartTransfer,
    isReadingAloud: () => false,
    ...overrides,
  };
}

const NEEDS: ActionNeed[] = ['data', 'chart', 'chart-data'];

describe('sheet Tell Me probe', () => {
  it('"data" follows the transfer table of the selection', () => {
    expect(createSheetProbe(hostFor([['a', 'b']]))('data')).toBe(true);
    expect(createSheetProbe(hostFor([['a']], undefined, { getTransferTable: () => null }))('data')).toBe(false);
  });

  it('"reading" follows the sheet read-aloud state, and a failing host never breaks the palette', () => {
    expect(createSheetProbe(hostFor([[1]]))('reading')).toBe(false);
    expect(createSheetProbe(hostFor([[1]], undefined, { isReadingAloud: () => true }))('reading')).toBe(true);
    const broken = hostFor([[1]], undefined, {
      isReadingAloud: () => {
        throw new Error('host gone');
      },
    });
    expect(createSheetProbe(broken)('reading')).toBe(true);
  });

  it('"chart" follows the transferable chart', () => {
    expect(createSheetProbe(hostFor([[1]]))('chart')).toBe(false);
    expect(createSheetProbe(hostFor([[1]], undefined, { getTransferChart: () => ({}) as ChartTransfer }))('chart')).toBe(true);
  });

  it('"chart-data" is true only when the selected data region holds numbers', () => {
    const numbers = hostFor([['month', 'sales'], ['jan', 10], ['feb', 20]], { startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
    expect(createSheetProbe(numbers)('chart-data')).toBe(true);
    const text = hostFor([['a', 'b'], ['c', 'd']], { startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
    expect(createSheetProbe(text)('chart-data')).toBe(false);
  });

  it('memoizes per need for one palette opening', () => {
    const getTransferTable = vi.fn(() => ({}) as Transfer);
    const probe = createSheetProbe(hostFor([[1]], undefined, { getTransferTable }));
    probe('data');
    probe('data');
    expect(getTransferTable).toHaveBeenCalledTimes(1);
  });

  it('never blocks an action when there is no host or the host throws', () => {
    for (const need of NEEDS) expect(createSheetProbe(null)(need), need).toBe(true);
    const throwing = hostFor([[1]], undefined, {
      getTransferTable: () => {
        throw new Error('boom');
      },
    });
    expect(createSheetProbe(throwing)('data')).toBe(true);
  });

  it('treats needs it does not know about as met', () => {
    expect(createSheetProbe(hostFor([[1]]))('object')).toBe(true);
  });
});
