import { describe, expect, it } from 'vitest';
import { recalculateWorkbook } from './calc-engine';
import { sortRange } from './data-ops';
import { renameSheet, renameSheetInFormula, validateSheetName } from './sheet-name';
import { deleteColsAt, deleteRowsAt, insertColsAt, insertRowsAt } from './structure-edit';
import { cellKey, createEmptySheet, createWorkbook, getCell, type Workbook } from './workbook-model';
import { parseUserInput } from './number-format';

function put(wb: Workbook, sheet: number, row: number, col: number, raw: string): void {
  wb.sheets[sheet].cells[cellKey(row, col)] = { raw, value: raw.startsWith('=') ? null : parseUserInput(raw).value };
}

function twoSheets(): Workbook {
  const wb = createWorkbook('t.xlsx', [createEmptySheet('Data', 's1'), createEmptySheet('Report', 's2')]);
  for (let r = 0; r < 3; r += 1) put(wb, 0, r, 0, String(r + 1));
  put(wb, 0, 4, 0, '=SUM(A1:A3)');
  put(wb, 1, 0, 0, '=Data!A5*2');
  put(wb, 1, 1, 0, '=SUM(Data!A1:A3)');
  recalculateWorkbook(wb);
  return wb;
}

describe('insert / delete rows and columns rewrite references', () => {
  it('a SUM over A1:A3 grows when a row is inserted inside, and the total cell moves down', () => {
    const wb = twoSheets();
    insertRowsAt(wb, 0, 1, 1);
    recalculateWorkbook(wb);
    const data = wb.sheets[0];
    expect(getCell(data, 5, 0)?.raw).toBe('=SUM(A1:A4)');
    expect(getCell(data, 5, 0)?.value).toBe(6);
    // formulas on other sheets that point at Data follow it
    expect(getCell(wb.sheets[1], 0, 0)?.raw).toBe('=Data!A6*2');
    expect(getCell(wb.sheets[1], 0, 0)?.value).toBe(12);
    expect(getCell(wb.sheets[1], 1, 0)?.raw).toBe('=SUM(Data!A1:A4)');
  });

  it('deleting a referenced row shrinks ranges and yields #REF! for a deleted cell reference', () => {
    const wb = twoSheets();
    put(wb, 0, 6, 0, '=A2');
    deleteRowsAt(wb, 0, 1, 1);
    recalculateWorkbook(wb);
    const data = wb.sheets[0];
    expect(getCell(data, 3, 0)?.raw).toBe('=SUM(A1:A2)');
    expect(getCell(data, 3, 0)?.value).toBe(4);
    expect(getCell(data, 5, 0)?.raw).toBe('=#REF!');
    expect(getCell(data, 5, 0)?.value).toEqual({ error: '#REF!' });
    expect(getCell(wb.sheets[1], 0, 0)?.raw).toBe('=Data!A4*2');
  });

  it('moves row heights, hidden rows, merges, frozen panes, filter and conditional rules', () => {
    const wb = twoSheets();
    const data = wb.sheets[0];
    data.rowHeights = { 1: 40, 2: 0, 6: 50 };
    data.merges = [{ startRow: 0, startCol: 2, endRow: 3, endCol: 3 }];
    data.freeze = { row: 2, col: 1 };
    data.filter = { range: { startRow: 0, startCol: 0, endRow: 4, endCol: 1 }, columns: { 1: ['x'] } };
    data.conditionalRules = [{ id: 'c1', kind: 'dataBar', range: { startRow: 2, startCol: 0, endRow: 3, endCol: 0 } }];
    insertRowsAt(wb, 0, 1, 2);
    expect(data.rowHeights).toEqual({ 3: 40, 4: 0, 8: 50 });
    expect(data.merges).toEqual([{ startRow: 0, startCol: 2, endRow: 5, endCol: 3 }]);
    expect(data.freeze).toEqual({ row: 4, col: 1 });
    expect(data.filter?.range).toEqual({ startRow: 0, startCol: 0, endRow: 6, endCol: 1 });
    expect(data.conditionalRules[0].range).toEqual({ startRow: 4, startCol: 0, endRow: 5, endCol: 0 });
    deleteRowsAt(wb, 0, 3, 2);
    expect(data.rowHeights).toEqual({ 6: 50 });
    expect(data.freeze?.row).toBe(3);
  });

  it('shifts column widths, drops a merge that collapses and re-keys filter columns on column edits', () => {
    const wb = twoSheets();
    const data = wb.sheets[0];
    data.colWidths = { 0: 100, 2: 120, 3: 0 };
    data.merges = [{ startRow: 0, startCol: 1, endRow: 1, endCol: 2 }, { startRow: 5, startCol: 4, endRow: 5, endCol: 5 }];
    data.filter = { range: { startRow: 0, startCol: 0, endRow: 4, endCol: 3 }, columns: { 2: ['a'], 3: ['b'] } };
    insertColsAt(wb, 0, 1, 1);
    expect(data.colWidths).toEqual({ 0: 100, 3: 120, 4: 0 });
    expect(data.filter?.columns).toEqual({ 3: ['a'], 4: ['b'] });
    deleteColsAt(wb, 0, 2, 2);
    expect(data.colWidths).toEqual({ 0: 100, 2: 0 });
    expect(data.merges).toEqual([{ startRow: 5, startCol: 3, endRow: 5, endCol: 4 }]);
  });

  it('rewrites chart ranges: own data range grows, other sheets series refs follow, deleted data keeps cached values', () => {
    const wb = twoSheets();
    wb.sheets[0].charts = [{ id: 'c', type: 'column', title: 't', dataRange: 'A1:B3', x: 0, y: 0, width: 100, height: 100 }];
    wb.sheets[1].charts = [{
      id: 'd', type: 'line', title: 'u', dataRange: '', x: 0, y: 0, width: 100, height: 100,
      series: [{ nameRef: 'Data!$A$1', catRef: 'Data!$A$2:$A$3', valRef: 'Data!$B$2:$B$3', values: [1, 2] }],
    }];
    insertRowsAt(wb, 0, 2, 1);
    expect(wb.sheets[0].charts[0].dataRange).toBe('A1:B4');
    expect(wb.sheets[1].charts[0].series?.[0]).toMatchObject({ nameRef: 'Data!$A$1', catRef: 'Data!$A$2:$A$4', valRef: 'Data!$B$2:$B$4' });
    deleteRowsAt(wb, 0, 0, 5);
    expect(wb.sheets[0].charts[0].dataRange).toBe('');
    const series = wb.sheets[1].charts[0].series?.[0];
    expect(series?.valRef).toBeUndefined();
    expect(series?.values).toEqual([1, 2]);
  });

  it('is a no-op for an unknown sheet or an empty count', () => {
    const wb = twoSheets();
    const before = JSON.stringify(wb);
    insertRowsAt(wb, 9, 0, 1);
    insertRowsAt(wb, 0, 0, 0);
    expect(JSON.stringify(wb)).toBe(before);
  });
});

describe('sortRange keeps relative references pointing at the same row', () => {
  it('sorts A1:B3 by column A and the =A*10 formulas follow their row', () => {
    const wb = createWorkbook('s.xlsx', [createEmptySheet('S', 's')]);
    [3, 1, 2].forEach((value, r) => {
      put(wb, 0, r, 0, String(value));
      put(wb, 0, r, 1, `=A${r + 1}*10`);
    });
    recalculateWorkbook(wb);
    sortRange(wb.sheets[0], { startRow: 0, startCol: 0, endRow: 2, endCol: 1 }, 0, true, false);
    recalculateWorkbook(wb);
    const sheet = wb.sheets[0];
    expect([0, 1, 2].map((r) => getCell(sheet, r, 0)?.value)).toEqual([1, 2, 3]);
    expect([0, 1, 2].map((r) => getCell(sheet, r, 1)?.raw)).toEqual(['=A1*10', '=A2*10', '=A3*10']);
    expect([0, 1, 2].map((r) => getCell(sheet, r, 1)?.value)).toEqual([10, 20, 30]);
  });

  it('keeps $-anchored references and references to the header row', () => {
    const wb = createWorkbook('s.xlsx', [createEmptySheet('S', 's')]);
    put(wb, 0, 0, 0, 'n');
    put(wb, 0, 0, 2, '100');
    [5, 4].forEach((value, i) => {
      put(wb, 0, i + 1, 0, String(value));
      put(wb, 0, i + 1, 1, `=A${i + 2}+$C$1`);
    });
    sortRange(wb.sheets[0], { startRow: 0, startCol: 0, endRow: 2, endCol: 1 }, 0, true, true);
    recalculateWorkbook(wb);
    expect(getCell(wb.sheets[0], 1, 1)?.raw).toBe('=A2+$C$1');
    expect(getCell(wb.sheets[0], 1, 1)?.value).toBe(104);
    expect(getCell(wb.sheets[0], 2, 1)?.value).toBe(105);
  });
});

describe('sheet rename', () => {
  it('validates empty, long, forbidden, apostrophe-edge and duplicate names', () => {
    const wb = twoSheets();
    expect(validateSheetName(wb, '   ')).toBe('empty');
    expect(validateSheetName(wb, 'x'.repeat(32))).toBe('tooLong');
    expect(validateSheetName(wb, 'x'.repeat(31))).toBeNull();
    for (const bad of ['A/B', 'A:B', 'A*B', 'A?B', 'A[1]', 'A\\B']) expect(validateSheetName(wb, bad)).toBe('invalidChars');
    expect(validateSheetName(wb, "'Data")).toBe('edgeQuote');
    expect(validateSheetName(wb, 'report')).toBe('duplicate');
    expect(validateSheetName(wb, 'report', 1)).toBeNull();
  });

  it('rewrites =Data!A2+1 on every sheet when Data is renamed, quoting where needed', () => {
    const wb = twoSheets();
    put(wb, 1, 3, 0, '=Data!A2+1');
    put(wb, 1, 4, 0, '=DATA!A1+Report!A1');
    wb.sheets[1].charts = [{
      id: 'd', type: 'line', title: 'u', dataRange: '', x: 0, y: 0, width: 1, height: 1,
      series: [{ valRef: 'Data!$B$2:$B$3' }],
    }];
    const result = renameSheet(wb, 0, '  Sales 2026 ');
    expect(result).toEqual({ ok: true, name: 'Sales 2026' });
    recalculateWorkbook(wb);
    expect(getCell(wb.sheets[1], 3, 0)?.raw).toBe("='Sales 2026'!A2+1");
    expect(getCell(wb.sheets[1], 3, 0)?.value).toBe(3);
    expect(getCell(wb.sheets[1], 4, 0)?.raw).toBe("='Sales 2026'!A1+Report!A1");
    expect(wb.sheets[1].charts[0].series?.[0].valRef).toBe("'Sales 2026'!$B$2:$B$3");
    expect(getCell(wb.sheets[1], 0, 0)?.value).toBe(12);
  });

  it('refuses a duplicate or invalid name without touching anything', () => {
    const wb = twoSheets();
    const before = JSON.stringify(wb);
    expect(renameSheet(wb, 0, 'REPORT')).toEqual({ ok: false, error: 'duplicate' });
    expect(renameSheet(wb, 0, 'A/B:C*?[x]')).toEqual({ ok: false, error: 'invalidChars' });
    expect(renameSheet(wb, 0, '')).toEqual({ ok: false, error: 'empty' });
    expect(JSON.stringify(wb)).toBe(before);
  });

  it('renameSheetInFormula leaves unqualified references and strings alone', () => {
    expect(renameSheetInFormula('=A1+Data!A1&"Data!A1"', 'Data', 'X')).toBe('=A1+X!A1&"Data!A1"');
  });
});
