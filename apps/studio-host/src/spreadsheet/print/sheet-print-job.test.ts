import { describe, expect, it } from 'vitest';
import type { RangeCoord } from '../engine/cell-ref';
import { createSampleWorkbook } from '../engine/sample-workbooks';
import { sheetFromRows, workbookOf } from '../test-support/grid-fixtures';
import { buildSheetPrintJob, headerRowsToRepeat } from './sheet-print-job';
import { HOP_APP_ACCENT } from '../../core/hop-brand-colors';

const rc = (startRow: number, startCol: number, endRow: number, endCol: number): RangeCoord => ({
  startRow,
  startCol,
  endRow,
  endCol,
});

const count = (haystack: string, needle: string) => haystack.split(needle).length - 1;

describe('buildSheetPrintJob', () => {
  it('prints the used range of the sample sheet: title row included, frozen rows repeated, chart below', () => {
    const wb = createSampleWorkbook('sales', 'en');
    const job = buildSheetPrintJob({ workbook: wb, selection: { sheetIndex: 0, range: rc(0, 0, 0, 0) }, scope: 'sheet', title: 'Sales Summary' });
    expect(job).not.toBeNull();
    expect(job!.rangeLabel).toBe('A1:F8');
    expect(job!.sheetName).toBe('Sales Summary');
    // frozen rows (title + header) go into <thead>, so a long table repeats them on every page
    const thead = /<thead[^>]*>(.*?)<\/thead>/s.exec(job!.html)?.[1] ?? '';
    expect(count(thead, '<tr')).toBe(2);
    expect(thead).toContain('Q1-Q4 Product Sales Dashboard');
    expect(thead).toContain('Annual Total');
    expect(job!.html).toContain('<h1');
    expect(job!.chartCount).toBe(1);
    expect(job!.html).toContain('hop-print-chart');
    expect(job!.html).toContain('<svg');
    expect(job!.pageCss).toMatch(/^@page \{ size: \d+(\.\d+)?mm \d+(\.\d+)?mm; margin: 12mm; \}$/);
  });

  it('prints values as displayed (currency, formulas) and keeps cell colors', () => {
    const wb = createSampleWorkbook('sales', 'en');
    const job = buildSheetPrintJob({ workbook: wb, selection: { sheetIndex: 0, range: rc(0, 0, 0, 0) }, scope: 'sheet' })!;
    expect(job.html).toContain('$18,400');
    expect(job.html).toContain('$28,300');
    expect(job.html).toContain(`background-color:${HOP_APP_ACCENT.sheet.toLowerCase()}`);
    expect(job.html).not.toContain('=SUM(');
  });

  it('prints only the selection and no charts for scope "selection"', () => {
    const wb = createSampleWorkbook('sales', 'en');
    const job = buildSheetPrintJob({ workbook: wb, selection: { sheetIndex: 0, range: rc(2, 0, 3, 2) }, scope: 'selection' })!;
    expect(job.rangeLabel).toBe('A3:C4');
    expect(job.chartCount).toBe(0);
    expect(job.html).not.toContain('<svg');
    expect(job.html).toContain('Alpha Pro');
    expect(job.html).not.toContain('Mobile Addon');
    expect(job.html).not.toContain('<h1');
  });

  it('lets a single selected cell stand for the table around it (title row dropped)', () => {
    const wb = createSampleWorkbook('sales', 'en');
    const job = buildSheetPrintJob({ workbook: wb, selection: { sheetIndex: 0, range: rc(3, 2, 3, 2) }, scope: 'selection' })!;
    expect(job.rangeLabel).toBe('A2:F8');
    expect(job.html).not.toContain('Q1-Q4 Product Sales Dashboard');
    expect(job.html).toContain('Product');
  });

  it('returns null for an empty sheet, an empty selection and an unknown sheet', () => {
    const blank = createSampleWorkbook('blank', 'en');
    expect(buildSheetPrintJob({ workbook: blank, selection: { sheetIndex: 0, range: rc(0, 0, 0, 0) }, scope: 'sheet' })).toBeNull();
    expect(buildSheetPrintJob({ workbook: blank, selection: { sheetIndex: 0, range: rc(0, 0, 4, 4) }, scope: 'selection' })).toBeNull();
    expect(buildSheetPrintJob({ workbook: blank, selection: { sheetIndex: 5, range: rc(0, 0, 0, 0) }, scope: 'sheet' })).toBeNull();
  });

  it('switches to landscape for a wide sheet and shrinks it to fit', () => {
    const wide = workbookOf(
      sheetFromRows([
        Array.from({ length: 14 }, (_, c) => `Column ${c + 1}`),
        Array.from({ length: 14 }, (_, c) => c * 1000),
      ]),
    );
    const job = buildSheetPrintJob({ workbook: wide, selection: { sheetIndex: 0, range: rc(0, 0, 0, 0) }, scope: 'sheet' })!;
    expect(job.orientation).toBe('landscape');
    expect(job.pageCss).toContain('size: 297mm 210mm');
  });

  it('paginates a long sheet and repeats the header on each page', () => {
    const rows: Array<Array<string | number>> = [['Name', 'Value']];
    for (let i = 1; i <= 120; i += 1) rows.push([`Item ${i}`, i * 3]);
    const wb = workbookOf(sheetFromRows(rows));
    const job = buildSheetPrintJob({ workbook: wb, selection: { sheetIndex: 0, range: rc(0, 0, 0, 0) }, scope: 'sheet' })!;
    expect(job.pageCount).toBeGreaterThan(1);
    expect(count(job.html, '<thead')).toBe(1);
    expect(job.html).toContain('display:table-header-group');
    expect(job.html).toContain('break-inside:avoid');
    expect(count(job.html, 'Item ')).toBe(120);
  });

  it('skips rows hidden by a filter', () => {
    const wb = workbookOf(sheetFromRows([['Name', 'Qty'], ['keep', 1], ['drop', 2], ['keep too', 3]]));
    wb.sheets[0].filter = { range: rc(0, 0, 3, 1), columns: { 0: ['keep', 'keep too'] } };
    const job = buildSheetPrintJob({ workbook: wb, selection: { sheetIndex: 0, range: rc(0, 0, 0, 0) }, scope: 'sheet' })!;
    expect(job.html).toContain('keep too');
    expect(job.html).not.toContain('drop');
  });

  it('escapes hostile cell text', () => {
    const wb = workbookOf(sheetFromRows([['Name', 'Note'], ['<img src=x onerror=alert(1)>', '"><script>alert(2)</script>']]));
    const job = buildSheetPrintJob({ workbook: wb, selection: { sheetIndex: 0, range: rc(0, 0, 0, 0) }, scope: 'sheet', title: '<b>t</b>' })!;
    expect(job.html).not.toContain('<img');
    expect(job.html).not.toContain('<script');
    expect(job.html).not.toContain('<b>');
    expect(job.html).toContain('&lt;img');
  });

  it('honours showGridlines = false', () => {
    const wb = workbookOf(sheetFromRows([['A', 'B'], [1, 2]]));
    wb.sheets[0].showGridlines = false;
    const job = buildSheetPrintJob({ workbook: wb, selection: { sheetIndex: 0, range: rc(0, 0, 0, 0) }, scope: 'sheet' })!;
    expect(job.html).not.toContain('border:0.25pt');
  });

  it('prints Korean text untouched', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    const job = buildSheetPrintJob({ workbook: wb, selection: { sheetIndex: 0, range: rc(0, 0, 0, 0) }, scope: 'sheet', title: '매출 요약' })!;
    expect(job.html).toContain('분기별 제품 매출 현황');
    expect(job.html).toContain('₩1,840,000');
  });
});

describe('headerRowsToRepeat', () => {
  it('uses the frozen rows inside the range', () => {
    const sheet = sheetFromRows([['t'], ['h1', 'h2'], [1, 2], [3, 4]]);
    sheet.freeze = { row: 2, col: 0 };
    expect(headerRowsToRepeat(sheet, rc(0, 0, 3, 1))).toBe(2);
    expect(headerRowsToRepeat(sheet, rc(1, 0, 3, 1))).toBe(1);
    expect(headerRowsToRepeat(sheet, rc(2, 0, 3, 1))).toBe(0);
  });

  it('never freezes the whole range', () => {
    const sheet = sheetFromRows([['a', 'b'], ['c', 'd']]);
    sheet.freeze = { row: 5, col: 0 };
    expect(headerRowsToRepeat(sheet, rc(0, 0, 1, 1))).toBe(1);
  });

  it('detects a text-only header (with the title above it) when nothing is frozen', () => {
    const sheet = sheetFromRows([['Report'], ['Name', 'Qty'], ['x', 1], ['y', 2]]);
    expect(headerRowsToRepeat(sheet, rc(0, 0, 3, 1))).toBe(2);
  });

  it('does not repeat a first row that holds numbers, nor a single row', () => {
    expect(headerRowsToRepeat(sheetFromRows([[1, 2], [3, 4]]), rc(0, 0, 1, 1))).toBe(0);
    expect(headerRowsToRepeat(sheetFromRows([['a', 'b']]), rc(0, 0, 0, 1))).toBe(0);
  });
});
