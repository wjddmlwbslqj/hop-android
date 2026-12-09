import { describe, expect, it } from 'vitest';
import { sheetFromRows } from '../test-support/grid-fixtures';
import { setCellFromUserInput } from './cell-edit';
import { resolveDataRegion } from './data-region';
import { cellKey, getCell } from './workbook-model';

describe('setCellFromUserInput', () => {
  it('deletes an empty unstyled cell but keeps a styled one', () => {
    const sheet = sheetFromRows([['a', { raw: 'b', style: { bold: true } }]]);
    setCellFromUserInput(sheet, 0, 0, '');
    setCellFromUserInput(sheet, 0, 1, '');
    expect(sheet.cells[cellKey(0, 0)]).toBeUndefined();
    expect(sheet.cells[cellKey(0, 1)]).toMatchObject({ raw: '', value: null, style: { bold: true } });
  });

  it('stores formulas raw with a pending value and keeps style and note', () => {
    const sheet = sheetFromRows([[{ raw: '1', style: { bold: true } }]]);
    sheet.cells[cellKey(0, 0)].note = 'n';
    setCellFromUserInput(sheet, 0, 0, '=1+2');
    expect(sheet.cells[cellKey(0, 0)]).toMatchObject({ raw: '=1+2', value: null, style: { bold: true }, note: 'n' });
  });

  it('parses numbers and infers a number format only when none exists', () => {
    const sheet = sheetFromRows([[null, { raw: '1', style: { numFmt: '0.00' } }]]);
    setCellFromUserInput(sheet, 0, 0, '12%');
    expect(getCell(sheet, 0, 0)?.value).toBeCloseTo(0.12);
    expect(getCell(sheet, 0, 0)?.style?.numFmt).toBeTruthy();
    setCellFromUserInput(sheet, 0, 1, '12%');
    expect(getCell(sheet, 0, 1)?.style?.numFmt).toBe('0.00');
  });

  it('keeps text as text', () => {
    const sheet = sheetFromRows([[null]]);
    setCellFromUserInput(sheet, 0, 0, 'hello');
    expect(getCell(sheet, 0, 0)).toMatchObject({ raw: 'hello', value: 'hello' });
  });
});

describe('resolveDataRegion', () => {
  const rows = [
    ['Report title', null, null],
    ['Name', 'Qty', 'Price'],
    ['a', 1, 2],
    ['b', 3, 4],
    [null, null, null],
    ['far', 9, 9],
  ];

  it('expands a single cell to its table and drops the title row', () => {
    const sheet = sheetFromRows(rows);
    expect(resolveDataRegion(sheet, { startRow: 3, startCol: 1, endRow: 3, endCol: 1 })).toEqual({
      startRow: 1, startCol: 0, endRow: 3, endCol: 2,
    });
  });

  it('uses a multi-cell selection as selected', () => {
    const sheet = sheetFromRows(rows);
    const picked = { startRow: 2, startCol: 0, endRow: 3, endCol: 1 };
    expect(resolveDataRegion(sheet, picked)).toEqual(picked);
  });

  it('leaves a lone cell on an empty sheet alone', () => {
    const sheet = sheetFromRows([[null]]);
    const cell = { startRow: 4, startCol: 4, endRow: 4, endCol: 4 };
    expect(resolveDataRegion(sheet, cell)).toEqual(cell);
  });
});
