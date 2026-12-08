import { describe, expect, it } from 'vitest';
import { readZipEntries } from '../../core/docx/zip';
import { createSampleWorkbook } from '../engine/sample-workbooks';
import { createEmptySheet, createWorkbook, getCell } from '../engine/workbook-model';
import { exportSheetToDelimited, parseDelimitedToWorkbook } from './csv-codec';
import { isSpreadsheetFileName, isXlsxZipBytes } from './spreadsheet-files';
import { readXlsxBytes } from './xlsx-read';
import { writeXlsxBytes } from './xlsx-write';

const decoder = new TextDecoder('utf-8');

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

  it('sanitizes Excel sheet names, emits activePane on frozen sheets, bookViews, and docProps metadata', async () => {
    const s1 = createEmptySheet("'Sales/Q1:2026*[Budget]?\\End'", 's1');
    s1.freeze = { row: 2, col: 1 };
    s1.cells['0:0'] = { raw: 'Header', value: 'Header' };

    const longTitle = 'VeryLongSheetTitle_12345678901234567890';
    const s2 = createEmptySheet(longTitle, 's2');
    const s3 = createEmptySheet(longTitle.toLowerCase(), 's3');

    const wb = createWorkbook('compat.xlsx', [s1, s2, s3]);
    const xlsxBytes = await writeXlsxBytes(wb);
    const entries = await readZipEntries(xlsxBytes);

    expect(entries.has('docProps/core.xml')).toBe(true);
    expect(entries.has('docProps/app.xml')).toBe(true);

    const rootRels = decoder.decode(entries.get('_rels/.rels'));
    expect(rootRels).toContain('Target="docProps/core.xml"');
    expect(rootRels).toContain('Target="docProps/app.xml"');

    const contentTypes = decoder.decode(entries.get('[Content_Types].xml'));
    expect(contentTypes).toContain('PartName="/docProps/core.xml"');
    expect(contentTypes).toContain('PartName="/docProps/app.xml"');

    const workbookXml = decoder.decode(entries.get('xl/workbook.xml'));
    expect(workbookXml).toContain('<bookViews><workbookView');
    const sheetNameMatches = [...workbookXml.matchAll(/<sheet name="([^"]+)"/g)].map((m) => m[1]);
    expect(sheetNameMatches).toHaveLength(3);
    for (const name of sheetNameMatches) {
      expect(name.length).toBeLessThanOrEqual(31);
      expect(name).not.toMatch(/[\[\]:*?\/\\]/);
      expect(name.startsWith("'")).toBe(false);
      expect(name.endsWith("'")).toBe(false);
    }
    expect(new Set(sheetNameMatches.map((n) => n.toLowerCase())).size).toBe(3);

    const sheet1Xml = decoder.decode(entries.get('xl/worksheets/sheet1.xml'));
    expect(sheet1Xml).toContain('activePane="bottomRight"');
    expect(sheet1Xml).toContain('state="frozen"');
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
