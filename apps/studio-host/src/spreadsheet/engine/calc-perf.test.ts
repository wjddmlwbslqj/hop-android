import { describe, expect, it } from 'vitest';
import { recalculateWorkbook } from './calc-engine';
import { cellKey, createEmptySheet, type Worksheet } from './workbook-model';
import { workbookOf } from '../test-support/grid-fixtures';

function constantSheet(rows: number, cols: number): Worksheet {
  const sheet = createEmptySheet('Big', 'big');
  for (let r = 0; r < rows; r += 1) {
    for (let c = 0; c < cols; c += 1) sheet.cells[cellKey(r, c)] = { raw: String(r + c), value: null };
  }
  return sheet;
}

describe('recalculateWorkbook on large sheets (sh-01)', () => {
  it('settles 250k constants quickly and fills their values', { retry: 2 }, () => {
    const sheet = constantSheet(5000, 50);
    const wb = workbookOf(sheet);
    const started = performance.now();
    recalculateWorkbook(wb);
    const elapsed = performance.now() - started;
    expect(sheet.cells[cellKey(4999, 49)].value).toBe(4999 + 49);
    expect(sheet.cells[cellKey(0, 0)].value).toBe(0);
    // Measured in this suite on one machine: ~200-240 ms now, ~730-760 ms before the constants bypassed the
    // per-pass cache. 450 ms separates the two; the retries absorb a run stalled by a loaded machine.
    expect(elapsed).toBeLessThan(450);
  });

  it('keeps formulas over constants correct (text, blanks, errors and references)', () => {
    const sheet = createEmptySheet('S', 's');
    sheet.cells[cellKey(0, 0)] = { raw: '5', value: null };
    sheet.cells[cellKey(1, 0)] = { raw: 'abc', value: null };
    sheet.cells[cellKey(2, 0)] = { raw: '', value: 'stale' };
    sheet.cells[cellKey(0, 1)] = { raw: '=A1*2', value: null };
    sheet.cells[cellKey(1, 1)] = { raw: '=A2&"!"', value: null };
    sheet.cells[cellKey(2, 1)] = { raw: '=SUM(A1:A3)+B1', value: null };
    sheet.cells[cellKey(3, 1)] = { raw: '=B4', value: null };
    recalculateWorkbook(workbookOf(sheet));
    expect(sheet.cells[cellKey(0, 0)].value).toBe(5);
    expect(sheet.cells[cellKey(2, 0)].value).toBeNull();
    expect(sheet.cells[cellKey(0, 1)].value).toBe(10);
    expect(sheet.cells[cellKey(1, 1)].value).toBe('abc!');
    expect(sheet.cells[cellKey(2, 1)].value).toBe(15);
    expect(sheet.cells[cellKey(3, 1)].value).toEqual({ error: '#CIRC!' });
  });
});
