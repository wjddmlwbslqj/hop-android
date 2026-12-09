import { describe, expect, it } from 'vitest';
import type { RangeCoord } from '../engine/cell-ref';
import { createSampleWorkbook } from '../engine/sample-workbooks';
import { cellKey, createEmptySheet } from '../engine/workbook-model';
import { sheetFromRows, workbookOf } from '../test-support/grid-fixtures';
import { normalizeCssColor } from './colors';
import { getSheetTableForTransfer, snapshotRangeForTransfer, snapshotToStringRows } from './table-transfer';
import { HOP_APP_ACCENT } from '../../core/hop-brand-colors';

const rc = (startRow: number, startCol: number, endRow: number, endCol: number): RangeCoord => ({
  startRow,
  startCol,
  endRow,
  endCol,
});
const cell = (row: number, col: number): RangeCoord => rc(row, col, row, col);

describe('getSheetTableForTransfer on the sales sample (title row 0, header row 1)', () => {
  const wb = createSampleWorkbook('sales', 'ko');

  it('auto-expands a single cell to the table, trims the title and keeps formatted text and styles', () => {
    const t = getSheetTableForTransfer(wb, { range: cell(3, 2) })!;
    expect(t.autoExpanded).toBe(true);
    expect(t.rangeLabel).toBe('A2:F8');
    expect(t.title).toBe('분기별 제품 매출 현황');
    expect(t.hasHeaderRow).toBe(true);
    expect(t.sheetName).toBe('매출 요약');
    expect(t.snapshot.rows).toBe(7);
    expect(t.snapshot.cols).toBe(6);
    const header = t.snapshot.cells[0][0];
    expect(header).toMatchObject({ text: '품목', bold: true, bg: HOP_APP_ACCENT.sheet.toLowerCase(), color: '#ffffff', align: 'center' });
    // The grid shows currency text, not the raw number.
    expect(t.snapshot.cells[2][1]).toMatchObject({ text: '₩1,260,000', align: 'right' });
    expect(t.snapshot.cells[2][5]).toMatchObject({ text: '₩6,400,000', bold: true });
    expect(t.snapshot.cells[5][0]).toMatchObject({ text: '총계', bold: true, bg: '#f1f5f9' });
    expect(t.snapshot.truncated).toEqual({ rows: 0, cols: 0, cells: 0 });
    expect(t.snapshot.colWidthsPx).toEqual([140, 110, 110, 110, 110, 120]);
    expect(t.snapshot.sourceRows).toEqual([1, 2, 3, 4, 5, 6, 7]);
  });

  it('uses a multi-cell selection as selected (no expansion, no title trimming)', () => {
    const t = getSheetTableForTransfer(wb, { range: rc(2, 1, 3, 2) })!;
    expect(t.autoExpanded).toBe(false);
    expect(t.rangeLabel).toBe('B3:C4');
    expect(t.title).toBeUndefined();
    expect(snapshotToStringRows(t.snapshot)).toEqual([
      ['₩1,840,000', '₩2,150,000'],
      ['₩1,260,000', '₩1,520,000'],
    ]);
    const forced = getSheetTableForTransfer(wb, { range: rc(0, 0, 3, 2) }, { trimExplicitSelection: true })!;
    expect(forced.rangeLabel).toBe('A2:C4');
    expect(getSheetTableForTransfer(wb, { range: cell(3, 2) }, { autoExpand: false })!.snapshot.rows).toBe(1);
  });

  it('picks the sheet by index and handles invalid sheets', () => {
    const t = getSheetTableForTransfer(wb, { sheetIndex: 1, range: cell(1, 0) })!;
    expect(t.sheetName).toBe('목표 비교');
    expect(t.rangeLabel).toBe('A1:B3');
    expect(snapshotToStringRows(t.snapshot)[1]).toEqual(['연간 총매출', '₩24,100,000']);
    expect(getSheetTableForTransfer(wb, { sheetIndex: 9, range: cell(0, 0) })).toBeNull();
    expect(snapshotRangeForTransfer(wb, rc(0, 0, 1, 1), { sheetIndex: 9 })).toMatchObject({ rows: 0, cols: 0 });
  });
});

describe('snapshotRangeForTransfer details', () => {
  it('shows error cells as Excel text, keeps blank header cells in place, formats dates and defaults alignments', () => {
    const sheet = sheetFromRows([
      ['Name', null, '날짜', 'Flag'],
      ['x', '=1/0', { raw: '45000', style: { numFmt: 'yyyy-mm-dd' } }, 'TRUE'],
      ['y', '=SQRT(-1)', '', '=NOPE()'],
    ]);
    const wb = workbookOf(sheet);
    const snap = snapshotRangeForTransfer(wb, rc(0, 0, 2, 3));
    expect(snapshotToStringRows(snap)).toEqual([
      ['Name', '', '날짜', 'Flag'],
      ['x', '#DIV/0!', '2023-03-15', 'TRUE'],
      ['y', '#NUM!', '', '#NAME?'],
    ]);
    expect(JSON.stringify(snap)).not.toContain('[object Object]');
    expect(snap.cells[1][2].align).toBe('right');
    expect(snap.cells[1][3].align).toBe('center');
    expect(snap.cells[0][1]).toEqual({ text: '' });
  });

  it('skips filter-hidden rows and zero-width columns and remaps merges', () => {
    const sheet = sheetFromRows([
      ['h1', 'h2', 'h3'],
      ['a', 'x', 'm'],
      ['b', 'y', 'm'],
      ['c', 'x', 'n'],
    ]);
    sheet.filter = { range: rc(0, 0, 3, 2), columns: { 1: ['x'] } };
    sheet.colWidths[1] = 0;
    sheet.merges.push(rc(1, 2, 3, 2)); // m / m / n column merged vertically
    const wb = workbookOf(sheet);
    const snap = snapshotRangeForTransfer(wb, rc(0, 0, 3, 2));
    expect(snapshotToStringRows(snap)).toEqual([
      ['h1', 'h3'],
      ['a', 'm'],
      ['c', 'n'],
    ]);
    expect(snap.sourceRows).toEqual([0, 1, 3]);
    expect(snap.sourceCols).toEqual([0, 2]);
    expect(snap.merges).toEqual([rc(1, 1, 2, 1)]);
    const all = snapshotRangeForTransfer(wb, rc(0, 0, 3, 2), { skipHidden: false });
    expect(all.rows).toBe(4);
    expect(all.cols).toBe(3);
  });

  it('overlays conditional-format colors as #rrggbb', () => {
    const sheet = sheetFromRows([['v'], [1], [5], [9]]);
    sheet.conditionalRules.push({ id: 'cf1', kind: 'colorScale', range: rc(1, 0, 3, 0) });
    sheet.conditionalRules.push({ id: 'cf2', kind: 'gt', range: rc(1, 0, 3, 0), operand: '8', bg: '#FFC7CE', color: '#9C0006' });
    const wb = workbookOf(sheet);
    const snap = snapshotRangeForTransfer(wb, rc(0, 0, 3, 0));
    for (const line of snap.cells.slice(1)) expect(line[0].bg).toMatch(/^#[0-9a-f]{6}$/);
    expect(snap.cells[3][0]).toMatchObject({ bg: '#ffc7ce', color: '#9c0006' });
    expect(snap.cells[0][0].bg).toBeUndefined();
    expect(snapshotRangeForTransfer(wb, rc(0, 0, 3, 0), { conditionalColors: false }).cells[3][0].bg).toBeUndefined();
  });

  it('caps rows and columns and reports what was dropped; stays quick', () => {
    const rows = Array.from({ length: 300 }, (_, r) => Array.from({ length: 60 }, (_, c) => `r${r}c${c}`));
    const wb = workbookOf(sheetFromRows(rows));
    const started = Date.now();
    const snap = snapshotRangeForTransfer(wb, rc(0, 0, 299, 59));
    expect(Date.now() - started).toBeLessThan(2000);
    expect(snap.rows).toBe(200);
    expect(snap.cols).toBe(50);
    expect(snap.truncated).toEqual({ rows: 100, cols: 10, cells: 0 });
    const small = snapshotRangeForTransfer(wb, rc(0, 0, 299, 59), { maxRows: 14, maxCols: 8 });
    expect(small.rows).toBe(14);
    expect(small.cols).toBe(8);
    expect(small.truncated).toMatchObject({ rows: 286, cols: 52 });
  });

  it('shortens very long text, counts it, and keeps Korean intact', () => {
    const long = '가'.repeat(12_000);
    const wb = workbookOf(sheetFromRows([[long, '한글 텍스트 😀']]));
    const snap = snapshotRangeForTransfer(wb, rc(0, 0, 0, 1));
    expect([...snap.cells[0][0].text]).toHaveLength(5000);
    expect(snap.cells[0][0].text.endsWith('…')).toBe(true);
    expect(snap.cells[0][1].text).toBe('한글 텍스트 😀');
    expect(snap.truncated?.cells).toBe(1);
    expect(snapshotRangeForTransfer(wb, rc(0, 0, 0, 1), { maxCellChars: 20_000 }).truncated?.cells).toBe(0);
  });

  it('cuts trailing blank rows/columns of an oversized selection but never the start', () => {
    const wb = workbookOf(sheetFromRows([['a', 'b'], ['c', 'd']]));
    const snap = snapshotRangeForTransfer(wb, rc(0, 0, 499, 51));
    expect(snap).toMatchObject({ rows: 2, cols: 2 });
    expect(snapshotRangeForTransfer(wb, rc(0, 0, 499, 51), { trimTrailingBlank: false }).rows).toBe(200);
    expect(snapshotRangeForTransfer(wb, rc(5, 5, 9, 9))).toMatchObject({ rows: 1, cols: 1 });
  });

  it('1x1 selection yields a one-cell snapshot', () => {
    const wb = workbookOf(sheetFromRows([['only']]));
    const snap = snapshotRangeForTransfer(wb, cell(0, 0));
    expect(snap.rows).toBe(1);
    expect(snap.cells).toEqual([[{ text: 'only' }]]);
  });
});

describe('getSheetTableForTransfer edge cases', () => {
  it('returns null for an empty sheet, a blank selection, and an all-hidden range', () => {
    const empty = workbookOf(createEmptySheet('Empty', 'e'));
    expect(getSheetTableForTransfer(empty, { range: cell(0, 0) })).toBeNull();
    expect(getSheetTableForTransfer(empty, { range: rc(0, 0, 4, 4) })).toBeNull();
    const hidden = sheetFromRows([['h', 'x'], ['a', 'x']]);
    hidden.rowHeights[0] = 0;
    hidden.rowHeights[1] = 0;
    expect(getSheetTableForTransfer(workbookOf(hidden), { range: rc(0, 0, 1, 1) })).toBeNull();
  });

  it('region touching the sheet edges and a lone populated cell', () => {
    const wb = workbookOf(sheetFromRows([['x']]));
    const t = getSheetTableForTransfer(wb, { range: cell(0, 0) })!;
    expect(t.rangeLabel).toBe('A1');
    expect(t.hasHeaderRow).toBe(true);
    const sparse = createEmptySheet('Far', 'f');
    sparse.cells[cellKey(499, 51)] = { raw: 'z', value: 'z' };
    const far = getSheetTableForTransfer(workbookOf(sparse), { range: cell(499, 51) })!;
    expect(far.rangeLabel).toBe('AZ500');
    expect(far.range).toEqual(cell(499, 51));
  });

  it('numeric first row is not reported as a header and a lone empty cell far away uses the used range', () => {
    const wb = workbookOf(sheetFromRows([[1, 2], [3, 4]]));
    expect(getSheetTableForTransfer(wb, { range: cell(0, 0) })!.hasHeaderRow).toBe(false);
    const t = getSheetTableForTransfer(wb, { range: cell(40, 20) })!;
    expect(t.autoExpanded).toBe(true);
    expect(t.rangeLabel).toBe('A1:B2');
  });

  it('merged title across the table is dropped together with the grid-visible header kept', () => {
    const sheet = sheetFromRows([
      ['Report', null, null],
      ['Item', 'Q1', 'Q2'],
      ['A', 1, 2],
    ]);
    sheet.merges.push(rc(0, 0, 0, 2));
    const t = getSheetTableForTransfer(workbookOf(sheet), { range: cell(2, 1) })!;
    expect(t.title).toBe('Report');
    expect(t.rangeLabel).toBe('A2:C3');
    expect(t.snapshot.merges).toEqual([]);
  });

  it('keeps a merge that stays inside the transferred table', () => {
    const sheet = sheetFromRows([
      ['h', 'h2', 'h3'],
      ['span', null, 'x'],
      ['a', 'b', 'c'],
    ]);
    sheet.merges.push(rc(1, 0, 1, 1));
    const t = getSheetTableForTransfer(workbookOf(sheet), { range: cell(2, 0) })!;
    expect(t.snapshot.merges).toEqual([rc(1, 0, 1, 1)]);
  });
});

describe('normalizeCssColor', () => {
  it.each([
    ['#ABC', '#aabbcc'],
    ['#107C41', '#107c41'],
    ['#107C41CC', '#107c41'],
    ['rgb(252, 165, 165)', '#fca5a5'],
    ['rgba(0, 0, 0, 0.5)', '#808080'],
    ['rgb(300, 0, 0)', '#ff0000'],
    ['red', undefined],
    ['', undefined],
    [undefined, undefined],
  ])('%s -> %s', (input, expected) => {
    expect(normalizeCssColor(input as string | undefined)).toBe(expected);
  });
});
