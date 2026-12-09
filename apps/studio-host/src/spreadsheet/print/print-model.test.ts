import { describe, expect, it } from 'vitest';
import type { RangeCoord } from '../engine/cell-ref';
import { createSampleWorkbook } from '../engine/sample-workbooks';
import { getSheetTableForTransfer } from '../transfer/table-transfer';
import type { TableSnapshot, TransferCell } from '../transfer/types';
import {
  buildSheetPrintDocument,
  buildSheetPrintHtml,
  chooseLayout,
  escapeHtml,
  estimateRowHeightMm,
  estimateTextLines,
  PAPER_A4,
  pageGeometry,
  paginateRows,
  planSheetPrint,
} from './print-model';
import { HOP_APP_ACCENT } from '../../core/hop-brand-colors';

const rc = (startRow: number, startCol: number, endRow: number, endCol: number): RangeCoord => ({
  startRow,
  startCol,
  endRow,
  endCol,
});

function snap(rows: string[][], extra: Partial<TableSnapshot> = {}, cell: Partial<TransferCell> = {}): TableSnapshot {
  return {
    rows: rows.length,
    cols: rows[0]?.length ?? 0,
    cells: rows.map((line) => line.map((text) => ({ text, ...cell }))),
    ...extra,
  };
}

const count = (haystack: string, needle: string) => haystack.split(needle).length - 1;

describe('escaping and hostile input', () => {
  it('escapes text, strips control characters and never emits raw tags', () => {
    const hostile = '<script>alert(1)</script>"><img src=x onerror=alert(2)> & \u0000\u0007 \'x\'';
    const html = buildSheetPrintHtml(snap([[hostile, '&amp;']]), { title: '<b>"T"</b>' });
    expect(html).not.toContain('<script');
    expect(html).not.toContain('<img');
    expect(html).not.toContain('<b>');
    expect(html).toContain('&lt;script&gt;alert(1)&lt;/script&gt;');
    expect(html).toContain('&amp;amp;');
    expect(html).toContain('&lt;b&gt;&quot;T&quot;&lt;/b&gt;');
    expect(html).not.toMatch(/[\u0000-\u0008]/);
    expect(escapeHtml("a<b>&'\"")).toBe('a&lt;b&gt;&amp;&#39;&quot;');
  });

  it('only emits normalized colors and whitelisted alignment, never arbitrary style text', () => {
    const cells: TransferCell[][] = [[
      { text: 'a', bg: 'red;background:url(javascript:alert(1))', color: '#fff;}</style><script>', align: 'left;color:red' as never },
      { text: 'b', bg: '#abc', color: 'rgb(1, 2, 3)', align: 'center', bold: true, italic: true, underline: true, strike: true },
    ]];
    const html = buildSheetPrintHtml({ rows: 1, cols: 2, cells });
    expect(html).not.toContain('javascript');
    expect(html).not.toContain('<script');
    expect(html).not.toContain('</style>');
    expect(html).toContain('text-align:left');
    expect(html).toContain('background-color:#aabbcc');
    expect(html).toContain('color:#010203');
    expect(html).toContain('text-align:center');
    expect(html).toContain('font-weight:700');
    expect(html).toContain('font-style:italic');
    expect(html).toContain('text-decoration:underline line-through');
  });

  it('survives extremely long text without blowing up', () => {
    const html = buildSheetPrintHtml(snap([['가'.repeat(50_000)]]));
    expect(html.length).toBeGreaterThan(50_000);
    expect(html).toContain('overflow-wrap:anywhere');
    expect(planSheetPrint(snap([['가'.repeat(50_000)]]))!.rowHeightsMm[0]).toBeGreaterThan(100);
  });
});

describe('table structure', () => {
  const rows = [
    ['품목', '1분기', '2분기'],
    ['알파', '₩1,000', '₩2,000'],
    ['베타', '₩3,000', '₩4,000'],
  ];

  it('renders a plain table with colgroup, repeating thead and non-splitting rows', () => {
    const html = buildSheetPrintHtml(snap(rows, { colWidthsPx: [120, 96, 96] }, { align: 'right' }), { title: '매출 현황' });
    expect(html.startsWith('<section class="hop-print-sheet">')).toBe(true);
    expect(html).toContain('<h1');
    expect(html).toContain('매출 현황');
    expect(count(html, '<table')).toBe(1);
    expect(count(html, '<col ')).toBe(3);
    expect(html).toContain('<thead style="display:table-header-group">');
    expect(count(html, '<th scope="col"')).toBe(3);
    expect(count(html, '<tr style="break-inside:avoid;page-break-inside:avoid')).toBe(3);
    expect(count(html, '<td')).toBe(6);
    expect(html).toContain('table-layout:fixed');
    expect(html).toContain('print-color-adjust:exact');
    expect(html).toContain('border:0.25pt solid #9ca3af');
    expect(html).toContain('width:31.75mm'); // 120px
  });

  it('honours repeatHeader (false, count) and gridlines off', () => {
    expect(buildSheetPrintHtml(snap(rows), { repeatHeader: false })).not.toContain('<thead');
    const two = buildSheetPrintHtml(snap(rows), { repeatHeader: 2 });
    expect(count(two, '<th ')).toBe(6);
    expect(count(buildSheetPrintHtml(snap(rows), { repeatHeader: 99 }), '<th ')).toBe(6);
    expect(buildSheetPrintHtml(snap(rows), { gridlines: false })).not.toContain('border:');
    expect(buildSheetPrintHtml(snap([['only']]))).not.toContain('<thead');
  });

  it('is empty for empty snapshots', () => {
    expect(buildSheetPrintHtml({ rows: 0, cols: 0, cells: [] })).toBe('');
    expect(planSheetPrint({ rows: 0, cols: 0, cells: [] })).toBeNull();
    expect(buildSheetPrintDocument({ rows: 1, cols: 0, cells: [[]] })).toBeNull();
  });

  it('renders colspan/rowspan for merges and omits covered cells; merges crossing the header edge are dropped', () => {
    const merged = snap(
      [['Title', '', '', ''], ['a', 'b', 'c', 'd'], ['x', '', 'y', 'z'], ['x2', '', 'y2', 'z2']],
      { merges: [rc(0, 0, 0, 3), rc(2, 0, 3, 0), rc(1, 1, 2, 1)] },
    );
    const html = buildSheetPrintHtml(merged, { repeatHeader: 2 });
    // Header (rows 0-1): the title merge stays; the 1,1-2,1 merge crosses the header edge -> dropped.
    expect(html).toContain('colspan="4"');
    expect(count(html, '<th')).toBe(2 + 4);
    // Body: rowspan merge inside rows 2-3 stays; its covered cell is omitted.
    expect(html).toContain('rowspan="2"');
    expect(count(html, '<td')).toBe(8 - 1);
  });
});

describe('layout and scaling', () => {
  it('prefers portrait when it fits, goes landscape for wide tables and squeezes extreme ones', () => {
    const narrow = planSheetPrint(snap([['a', 'b', 'c']], { colWidthsPx: [96, 96, 96] }))!;
    expect(narrow.layout).toMatchObject({ orientation: 'portrait', colScale: 1, fontScale: 1, squeezed: false });
    expect(narrow.pageCss).toBe('@page { size: 210mm 297mm; margin: 12mm; }');

    const wide = planSheetPrint(snap([Array(12).fill('x')], { colWidthsPx: Array(12).fill(120) }))!;
    expect(wide.layout.orientation).toBe('landscape');
    expect(wide.pageCss).toBe('@page { size: 297mm 210mm; margin: 12mm; }');
    expect(wide.layout.colScale).toBeLessThan(1);
    expect(wide.colWidthsMm.reduce((a, b) => a + b, 0)).toBeLessThanOrEqual(wide.geometry.printableWidthMm + 0.1);

    const huge = planSheetPrint(snap([Array(40).fill('x')], { colWidthsPx: Array(40).fill(120) }))!;
    expect(huge.layout.squeezed).toBe(true);
    expect(huge.layout.fontScale).toBe(0.5);
    expect(huge.fontPt).toBe(5);
    expect(huge.colWidthsMm.reduce((a, b) => a + b, 0)).toBeLessThanOrEqual(huge.geometry.printableWidthMm + 0.5);
  });

  it('respects an explicit orientation, paper size, margin and font options', () => {
    const forced = planSheetPrint(snap([['a']]), { orientation: 'landscape', pageWidthMm: 215.9, pageHeightMm: 279.4, marginMm: 10, baseFontPt: 12 })!;
    expect(forced.geometry).toMatchObject({ orientation: 'landscape', pageWidthMm: 279.4, pageHeightMm: 215.9, printableWidthMm: 259.4 });
    expect(forced.pageCss).toBe('@page { size: 279.4mm 215.9mm; margin: 10mm; }');
    expect(forced.fontPt).toBe(12);
  });

  it('chooseLayout boundary: portrait is kept at exactly 75 % fit', () => {
    const printable = pageGeometry(PAPER_A4, 'portrait', 12).printableWidthMm; // 186
    expect(chooseLayout(printable / 0.75, PAPER_A4, 12, 'auto', 0.5).orientation).toBe('portrait');
    expect(chooseLayout(printable / 0.74, PAPER_A4, 12, 'auto', 0.5).orientation).toBe('landscape');
  });
});

describe('text height estimates and pagination', () => {
  it('estimates wrapped lines for Latin and CJK text and explicit newlines', () => {
    expect(estimateTextLines('abc', 40, 10)).toBe(1);
    expect(estimateTextLines('가'.repeat(30), 30, 10)).toBeGreaterThan(estimateTextLines('a'.repeat(30), 30, 10));
    expect(estimateTextLines('a\nb\nc', 40, 10)).toBe(3);
    expect(estimateTextLines('', 40, 10)).toBe(1);
    expect(estimateRowHeightMm(['a', '가'.repeat(60)], [30, 30], 10, 5)).toBeGreaterThan(estimateRowHeightMm(['a', 'b'], [30, 30], 10, 5));
    expect(estimateRowHeightMm([], [], 10, 12)).toBe(12);
  });

  it('paginates by height without splitting rows and isolates oversized rows', () => {
    expect(paginateRows([], { pageHeightMm: 100, headerHeightMm: 10 })).toEqual([]);
    const even = paginateRows(Array(10).fill(10), { pageHeightMm: 50, headerHeightMm: 10 });
    expect(even).toEqual([{ startRow: 0, endRow: 3 }, { startRow: 4, endRow: 7 }, { startRow: 8, endRow: 9 }]);
    const tall = paginateRows([10, 200, 10], { pageHeightMm: 50, headerHeightMm: 0 });
    expect(tall).toEqual([{ startRow: 0, endRow: 0 }, { startRow: 1, endRow: 1 }, { startRow: 2, endRow: 2 }]);
    const withTitle = paginateRows(Array(4).fill(10), { pageHeightMm: 50, headerHeightMm: 10, firstPageExtraMm: 20 });
    expect(withTitle[0]).toEqual({ startRow: 0, endRow: 1 });
  });

  it('explicit pagination yields one table per page, header repeated, break after all but the last', () => {
    const body = Array.from({ length: 120 }, (_, i) => [`row ${i}`, `v${i}`]);
    const input = snap([['이름', '값'], ...body], {}, {});
    const doc = buildSheetPrintDocument(input, { pagination: 'explicit', title: '긴 표' })!;
    expect(doc.pageCount).toBeGreaterThan(1);
    expect(count(doc.html, '<table')).toBe(doc.pageCount);
    expect(count(doc.html, '<thead')).toBe(doc.pageCount);
    expect(count(doc.html, 'break-after:page')).toBe(doc.pageCount - 1);
    expect(count(doc.html, '<h1')).toBe(1);
    // Every body row exactly once.
    for (const i of [0, 59, 119]) expect(count(doc.html, `>row ${i}<`)).toBe(1);
    expect(count(doc.html, '<td')).toBe(120 * 2);
  });

  it('css pagination keeps a single table whose page count matches the estimate', () => {
    const body = Array.from({ length: 120 }, (_, i) => [`r${i}`, 'x']);
    const doc = buildSheetPrintDocument(snap([['h', 'h2'], ...body]))!;
    expect(count(doc.html, '<table')).toBe(1);
    expect(doc.pageCount).toBeGreaterThan(1);
    expect(doc.orientation).toBe('portrait');
    expect(doc.scale).toBe(1);
  });

  it('caps oversized snapshots by cell count and reports dropped rows', () => {
    const rows = Array.from({ length: 1000 }, (_, i) => ['a', 'b', String(i)]);
    const doc = buildSheetPrintDocument(snap(rows), { maxCells: 300 })!;
    expect(doc.droppedRows).toBe(900);
    expect(count(doc.html, '<tr')).toBe(100);
  });
});

describe('end to end with the sales sample', () => {
  it('prints the transferred table with Korean headers, currency and header colors', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    const table = getSheetTableForTransfer(wb, { range: rc(3, 2, 3, 2) }, { maxRows: 500 })!;
    const doc = buildSheetPrintDocument(table.snapshot, { title: wb.title, repeatHeader: true })!;
    expect(doc.html).toContain('매출 대시보드.xlsx');
    expect(doc.html).toContain('₩1,260,000');
    expect(doc.html).toContain(`background-color:${HOP_APP_ACCENT.sheet.toLowerCase()}`);
    expect(doc.html).toContain('color:#ffffff');
    expect(doc.orientation).toBe('portrait');
    expect(doc.pageCount).toBe(1);
  });
});
