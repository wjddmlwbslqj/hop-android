import { describe, expect, it } from 'vitest';
import type { RangeCoord } from '../engine/cell-ref';
import { GRID_MAX_COLS, GRID_MAX_ROWS } from '../engine/size-caps';
import { cellKey, createEmptySheet, type Worksheet } from '../engine/workbook-model';
import { workbookOf } from '../test-support/grid-fixtures';
import { buildSheetPrintJob } from './sheet-print-job';

const rc = (startRow: number, startCol: number, endRow: number, endCol: number): RangeCoord => ({
  startRow, startCol, endRow, endCol,
});

function filledSheet(rows: number, cols: number): Worksheet {
  const sheet = createEmptySheet('Data', 'data');
  for (let r = 0; r < rows; r += 1) {
    for (let c = 0; c < cols; c += 1) {
      const text = c === 0 ? `row-${r + 1}` : String(r + c);
      sheet.cells[cellKey(r, c)] = { raw: text, value: c === 0 ? text : r + c };
    }
  }
  return sheet;
}

describe('sheet print covers the used range (sh-06)', () => {
  it('prints every row of a sheet longer than the old 500-row cap, without an omission notice', () => {
    const wb = workbookOf(filledSheet(1200, 3));
    const job = buildSheetPrintJob({ workbook: wb, selection: { sheetIndex: 0, range: rc(0, 0, 0, 0) }, scope: 'sheet' })!;
    expect(job.rangeLabel).toBe('A1:C1200');
    expect(job.omittedRows).toBe(0);
    expect(job.html).toContain('row-1200');
    expect(job.html).toContain('row-501');
  });

  it('prints columns past the old 52-column cap', () => {
    const wb = workbookOf(filledSheet(4, 60));
    const job = buildSheetPrintJob({ workbook: wb, selection: { sheetIndex: 0, range: rc(0, 0, 0, 0) }, scope: 'sheet' })!;
    expect(job.rangeLabel).toBe('A1:BH4');
    expect(job.omittedRows).toBe(0);
  });

  it('prints a selection that lies beyond the former cap', () => {
    const wb = workbookOf(filledSheet(900, 4));
    const job = buildSheetPrintJob({ workbook: wb, selection: { sheetIndex: 0, range: rc(600, 0, 700, 3) }, scope: 'selection' })!;
    expect(job.rangeLabel).toBe('A601:D701');
    expect(job.html).toContain('row-701');
  });

  it('prints rows past the grid cap too (the grid cannot show them, the printout can)', () => {
    const sheet = filledSheet(3, 3);
    sheet.cells[cellKey(GRID_MAX_ROWS + 4, 0)] = { raw: 'far-row', value: 'far-row' };
    const job = buildSheetPrintJob({ workbook: workbookOf(sheet), selection: { sheetIndex: 0, range: rc(0, 0, 0, 0) }, scope: 'sheet' })!;
    expect(job.omittedRows).toBe(0);
    expect(job.html).toContain('far-row');
  });

  it('prints columns past the grid cap too', () => {
    const sheet = filledSheet(3, 3);
    sheet.cells[cellKey(0, GRID_MAX_COLS + 2)] = { raw: 'far-col', value: 'far-col' };
    const job = buildSheetPrintJob({ workbook: workbookOf(sheet), selection: { sheetIndex: 0, range: rc(0, 0, 0, 0) }, scope: 'sheet' })!;
    expect(job.omittedRows).toBe(0);
    expect(job.html).toContain('far-col');
  });

  it('reports the rows an oversized printout leaves out instead of cutting them silently', () => {
    const wb = workbookOf(filledSheet(30_000, 8)); // 240,000 cells; the printout is limited to 150,000
    const job = buildSheetPrintJob({ workbook: wb, selection: { sheetIndex: 0, range: rc(0, 0, 0, 0) }, scope: 'sheet' })!;
    expect(job.omittedRows).toBe(30_000 - Math.floor(150_000 / 8));
    expect(job.html).toContain('row-18750');
    expect(job.html).not.toContain('row-18751<');
  }, 30_000);
});
