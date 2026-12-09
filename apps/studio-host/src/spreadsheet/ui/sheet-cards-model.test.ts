import { describe, expect, it } from 'vitest';
import { cellKey, createEmptySheet } from '../engine/workbook-model';
import { buildCardsModel, cardNumber } from './sheet-cards-model';

function sheetWith(cells: Array<[number, number, string]>) {
  const sheet = createEmptySheet('S', 's');
  for (const [r, c, text] of cells) sheet.cells[cellKey(r, c)] = { raw: text, value: text };
  return sheet;
}

describe('buildCardsModel', () => {
  it('lists data rows that have content, skipping the header row and blank rows (legacy sheet view)', () => {
    const sheet = sheetWith([
      [0, 0, 'Name'],
      [0, 1, 'Qty'],
      [1, 0, 'Pen'],
      [3, 1, '2'],
    ]);
    const model = buildCardsModel(sheet);
    expect(model).toEqual({ maxRow: 3, maxCol: 1, firstDataRow: 1, rows: [1, 3] });
  });

  it('uses the logical bounds and keeps blank rows when given (side sheet)', () => {
    const sheet = sheetWith([[0, 0, 'Name']]);
    const model = buildCardsModel(sheet, { bounds: { rows: 4, cols: 3 } });
    expect(model.maxRow).toBe(3);
    expect(model.maxCol).toBe(2);
    expect(model.rows).toEqual([1, 2, 3]);
  });

  it('treats firstDataRow 0 as a table without a header', () => {
    const sheet = sheetWith([[0, 0, 'a']]);
    expect(buildCardsModel(sheet, { bounds: { rows: 2, cols: 1 }, firstDataRow: 0 }).rows).toEqual([0, 1]);
    expect(buildCardsModel(sheet, { firstDataRow: 0 }).rows).toEqual([0]);
  });

  it('survives an empty sheet and a one-row table', () => {
    expect(buildCardsModel(createEmptySheet('S', 's')).rows).toEqual([]);
    expect(buildCardsModel(sheetWith([[0, 0, 'h']]), { bounds: { rows: 1, cols: 1 } }).rows).toEqual([]);
  });

  it('numbers cards from the first data row', () => {
    expect(cardNumber(1, 1)).toBe(1);
    expect(cardNumber(0, 0)).toBe(1);
    expect(cardNumber(5, 1)).toBe(5);
  });
});
