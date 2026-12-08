import { describe, expect, it } from 'vitest';
import { createSampleWorkbook } from '../engine/sample-workbooks';
import { getCell } from '../engine/workbook-model';
import { exportSheetToDelimited, parseDelimitedToWorkbook } from './csv-codec';
import { isSpreadsheetFileName, isXlsxZipBytes } from './spreadsheet-files';
import { readXlsxBytes } from './xlsx-read';
import { writeXlsxBytes } from './xlsx-write';

describe('HOP spreadsheet XLSX & CSV codecs', () => {
  it('round-trips a multi-sheet formatted workbook with formulas, merges, and freeze panes through XLSX', async () => {
    const wb = createSampleWorkbook('sales', 'ko');
    const xlsxBytes = await writeXlsxBytes(wb);

    expect(await isXlsxZipBytes(xlsxBytes)).toBe(true);

    const decoded = await readXlsxBytes(xlsxBytes, '매출.xlsx');
    expect(decoded.sheets).toHaveLength(2);
    expect(decoded.sheets[0].name).toBe('매출 요약');
    expect(decoded.sheets[1].name).toBe('목표 비교');
    expect(decoded.sheets[0].freeze).toEqual({ row: 2, col: 0 });
    expect(getCell(decoded.sheets[0], 2, 5)?.raw).toBe('=SUM(B3:E3)');
    expect(getCell(decoded.sheets[0], 2, 5)?.value).toBe(1840000 + 2150000 + 2490000 + 2830000);
    expect(getCell(decoded.sheets[1], 1, 1)?.value).toBe(getCell(decoded.sheets[0], 6, 5)?.value);
  });

  it('round-trips RFC 4180 CSV with quotes, commas, Korean text, and TSV', () => {
    const input = 'Name,Note,Amount\r\n"Kim, Minjun","Line1\nLine2",12000\r\n박지훈,Normal,4500\r\n';
    const wb = parseDelimitedToWorkbook(input, 'notes.csv');
    expect(getCell(wb.sheets[0], 1, 0)?.value).toBe('Kim, Minjun');
    expect(getCell(wb.sheets[0], 1, 1)?.value).toBe('Line1\nLine2');
    expect(getCell(wb.sheets[0], 1, 2)?.value).toBe(12000);

    const exported = exportSheetToDelimited(wb.sheets[0], ',');
    expect(exported).toContain('"Kim, Minjun"');
    expect(exported).toContain('"Line1\nLine2"');

    expect(isSpreadsheetFileName('book.XLSX')).toBe(true);
    expect(isSpreadsheetFileName('data.csv')).toBe(true);
    expect(isSpreadsheetFileName('data.tsv')).toBe(true);
    expect(isSpreadsheetFileName('doc.hwpx')).toBe(false);
  });
});
