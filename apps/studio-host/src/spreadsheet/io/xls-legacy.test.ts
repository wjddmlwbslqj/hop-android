import { describe, expect, it } from 'vitest';
import { findOleStream, parseOleDirectory } from '../../core/ole2';
import { createEmptySheet, createWorkbook, getCell, type Workbook } from '../engine/workbook-model';
import { readRecords, REC } from './biff-records';
import { isXlsOle2Bytes, readXls } from './xls-legacy-read';
import { writeXls } from './xls-legacy-write';

const LONG_TEXT = '가나다라마바사'.repeat(900);

export function buildXlsFixture(): Workbook {
  const s1 = createEmptySheet('매출', 's1');
  s1.cells['0:0'] = { raw: '품목', value: '품목', style: { bold: true, hAlign: 'center' } };
  s1.cells['0:1'] = { raw: 'Amount', value: 'Amount', style: { italic: true, fontSizePt: 14, fontFamily: 'Malgun Gothic' } };
  s1.cells['1:0'] = { raw: '사과', value: '사과' };
  s1.cells['1:1'] = { raw: '1234.5', value: 1234.5, style: { numFmt: '#,##0.00' } };
  s1.cells['2:0'] = { raw: 'TRUE', value: true };
  s1.cells['2:1'] = { raw: '=B2*2', value: 2469 };
  s1.cells['3:0'] = { raw: '#DIV/0!', value: { error: '#DIV/0!' } };
  s1.cells['3:1'] = { raw: '-42', value: -42, style: { color: '#ff0000', wrap: true } };
  s1.cells['4:0'] = { raw: LONG_TEXT, value: LONG_TEXT };
  s1.cells['5:0'] = { raw: "'=not a formula", value: '=not a formula' };
  s1.merges.push({ startRow: 6, endRow: 7, startCol: 0, endCol: 2 });
  s1.freeze = { row: 1, col: 0 };
  s1.colWidths[0] = 180;
  s1.rowHeights[0] = 40;
  const s2 = createEmptySheet('Second', 's2');
  for (let r = 0; r < 600; r += 1) s2.cells[`${r}:0`] = { raw: `row ${r}`, value: `row ${r}` };
  s2.cells['70000:0'] = { raw: 'beyond', value: 'beyond' };
  s2.charts.push({ id: 'c1', type: 'column', title: 'x', dataRange: 'A1:A3', x: 0, y: 0, width: 10, height: 10 });
  return createWorkbook('sales.xlsx', [s1, s2]);
}

describe('BIFF8 .xls write and read', () => {
  const { bytes, notices } = writeXls(buildXlsFixture());

  it('writes an OLE2 Workbook stream with the expected substreams', () => {
    expect(isXlsOle2Bytes(bytes)).toBe(true);
    const stream = findOleStream(parseOleDirectory(bytes)!, 'Workbook')!;
    const ids = readRecords(stream).map((r) => r.id);
    expect(ids.filter((id) => id === REC.BOF)).toHaveLength(3);
    expect(ids.filter((id) => id === REC.EOF)).toHaveLength(3);
    expect(ids).toContain(REC.CONTINUE);
    expect(ids).toContain(REC.EXTSST);
  });

  it('reports formulas, charts, colors and clipped cells instead of dropping them silently', () => {
    const keys = notices.map((n) => n.key);
    expect(keys).toEqual([
      'hop.xlsLegacy.formulasAsValues',
      'hop.xlsLegacy.chartsDropped',
      'hop.xlsLegacy.formattingDropped',
      'hop.xlsLegacy.cellsClipped',
    ]);
  });

  it('round-trips values, basic styles and layout through the reader', () => {
    const { workbook, notices: readNotices } = readXls(bytes, 'sales.xls');
    expect(readNotices).toEqual([]);
    expect(workbook.sheets.map((s) => s.name)).toEqual(['매출', 'Second']);
    const [s1, s2] = workbook.sheets;
    expect(getCell(s1, 0, 0)?.style).toMatchObject({ bold: true, hAlign: 'center' });
    expect(getCell(s1, 0, 1)?.style).toMatchObject({ italic: true, fontSizePt: 14, fontFamily: 'Malgun Gothic' });
    expect(getCell(s1, 1, 1)).toMatchObject({ value: 1234.5, style: { numFmt: '#,##0.00' } });
    expect(getCell(s1, 2, 0)?.value).toBe(true);
    expect(getCell(s1, 2, 1)?.value).toBe(2469);
    expect(getCell(s1, 3, 0)?.value).toEqual({ error: '#DIV/0!' });
    expect(getCell(s1, 3, 1)?.style?.wrap).toBe(true);
    expect(getCell(s1, 4, 0)?.value).toBe(LONG_TEXT);
    expect(getCell(s1, 5, 0)).toMatchObject({ raw: "'=not a formula", value: '=not a formula' });
    expect(s1.merges).toEqual([{ startRow: 6, endRow: 7, startCol: 0, endCol: 2 }]);
    expect(s1.freeze).toEqual({ row: 1, col: 0 });
    expect(s1.colWidths[0]).toBe(180);
    expect(s1.rowHeights[0]).toBe(40);
    expect(getCell(s2, 599, 0)?.value).toBe('row 599');
    expect(getCell(s2, 70000, 0)).toBeUndefined();
  });
});
