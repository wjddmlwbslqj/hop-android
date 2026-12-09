import { describe, expect, it } from 'vitest';
import { getCell } from '../engine/workbook-model';
import { buildSheetTableSnapshot } from '../table-insert';
import type { TableSnapshot } from '../transfer/types';
import { SheetEditorState } from './editor-state';
import {
  DEFAULT_TABLE_PALETTE,
  createTableWorkbook,
  isTableSnapshotLike,
  plainTextCell,
  tableSnapshotFromWorkbook,
  tableSnapshotToSheetTable,
  workbookFromTableSnapshot,
} from './table-workbook';

const labels = { sheetName: 'Table', total: 'Total' };

function stateFor(rows: number, cols: number, opts: { headerRow: boolean; totalRow: boolean }): SheetEditorState {
  const workbook = createTableWorkbook(rows, cols, { ...opts, labels });
  return new SheetEditorState(workbook, { rows, cols }, { maxRows: 30, maxCols: 15 });
}

describe('createTableWorkbook', () => {
  it('styles the header row like the original document table builder', () => {
    const wb = createTableWorkbook(4, 3, { headerRow: true, totalRow: false, labels });
    const style = getCell(wb.sheets[0], 0, 1)?.style;
    expect(style).toEqual({ bold: true, bg: DEFAULT_TABLE_PALETTE.headerBg, color: DEFAULT_TABLE_PALETTE.headerText, hAlign: 'center' });
    expect(getCell(wb.sheets[0], 1, 1)).toBeUndefined();
    expect(wb.sheets[0].colWidths[0]).toBe(105);
  });

  it('adds a SUM total row that skips the header', () => {
    const state = stateFor(5, 3, { headerRow: true, totalRow: true });
    expect(getCell(state.sheet, 4, 0)?.raw).toBe('Total');
    // rows are 1-based in formulas: header = row 1, data = rows 2..4, total = row 5
    expect(getCell(state.sheet, 4, 1)?.raw).toBe('=SUM(B2:B4)');
    state.writeCell(1, 1, '10');
    state.writeCell(2, 1, '5');
    const snapshot = tableSnapshotFromWorkbook(state.workbook, state.bounds);
    expect(snapshot.cells[4][1].text).toBe('15');
    expect(snapshot.cells[4][0].text).toBe('Total');
    expect(snapshot.cells[4][1].bold).toBe(true);
    expect(snapshot.cells[4][1].align).toBe('right');
  });

  it('has no header or total styling when both are off', () => {
    const wb = createTableWorkbook(2, 2, { headerRow: false, totalRow: false, labels });
    expect(Object.keys(wb.sheets[0].cells)).toHaveLength(0);
  });

  it('accepts a custom palette', () => {
    const wb = createTableWorkbook(2, 2, { headerRow: true, totalRow: false, labels, palette: { headerBg: '#112233', headerText: '#ffffff', totalBg: '#eeeeee', bodyBg: '#fafafa' } });
    expect(getCell(wb.sheets[0], 0, 0)?.style?.bg).toBe('#112233');
    expect(getCell(wb.sheets[0], 1, 0)?.style?.bg).toBe('#fafafa');
  });
});

describe('tableSnapshotFromWorkbook (visible text)', () => {
  it('uses formula results and number formats, not raw input', () => {
    const state = stateFor(3, 3, { headerRow: true, totalRow: false });
    state.writeCell(0, 0, 'Item');
    state.writeCell(1, 0, '1234567');
    state.commitCell(1, 1, '=A2*2');
    state.writeCell(2, 0, '12%');
    state.writeCell(2, 1, '=1/0');
    const snapshot = tableSnapshotFromWorkbook(state.workbook, state.bounds);
    expect(snapshot.rows).toBe(3);
    expect(snapshot.cols).toBe(3);
    expect(snapshot.cells[0][0].text).toBe('Item');
    expect(snapshot.cells[1][1].text).toBe('2469134');
    // typing 12% infers a percent format; the document gets what the grid shows
    expect(snapshot.cells[2][0].text).toBe('12.0%');
    expect(snapshot.cells[2][1].text).not.toBe('=1/0');
    expect(snapshot.cells.flat().every((cell) => !cell.text.startsWith('=SUM'))).toBe(true);
  });

  it('keeps blank rows and columns and the exact size', () => {
    const state = stateFor(4, 3, { headerRow: false, totalRow: false });
    state.writeCell(0, 0, 'only');
    const snapshot = tableSnapshotFromWorkbook(state.workbook, state.bounds);
    expect(snapshot.rows).toBe(4);
    expect(snapshot.cols).toBe(3);
    expect(snapshot.cells).toHaveLength(4);
    expect(snapshot.cells[3][2].text).toBe('');
  });

  it('carries bg, bold, color, align and merges', () => {
    const state = stateFor(3, 3, { headerRow: false, totalRow: false });
    state.select({ row: 0, col: 0 }, { row: 0, col: 1 });
    state.setStyle({ bold: true, bg: '#ffeecc', color: '#112233', hAlign: 'right' });
    state.toggleMerge();
    const snapshot = tableSnapshotFromWorkbook(state.workbook, state.bounds);
    expect(snapshot.cells[0][0]).toMatchObject({ bold: true, bg: '#ffeecc', color: '#112233', align: 'right' });
    expect(snapshot.merges).toEqual([{ startRow: 0, startCol: 0, endRow: 0, endCol: 1 }]);
  });

  it('matches the document insert path (buildSheetTableSnapshot) for the same workbook', () => {
    const state = stateFor(4, 3, { headerRow: true, totalRow: true });
    ['Name', 'Qty', 'Price'].forEach((text, c) => state.writeCell(0, c, text));
    state.writeCell(1, 0, 'Pen');
    state.writeCell(1, 1, '3');
    state.writeCell(1, 2, '1200');
    state.writeCell(2, 0, 'Ink');
    state.writeCell(2, 1, '2');
    state.writeCell(2, 2, '800');
    state.select({ row: 1, col: 0 }, { row: 1, col: 1 });
    state.toggleMerge();
    const legacy = buildSheetTableSnapshot(state.workbook, 0, 4, 3, { headerRow: true });
    const converted = tableSnapshotToSheetTable(tableSnapshotFromWorkbook(state.workbook, state.bounds), true);
    expect(converted.rows).toBe(legacy.rows);
    expect(converted.cols).toBe(legacy.cols);
    expect(converted.merges).toEqual(legacy.merges);
    for (let r = 0; r < legacy.rows; r += 1) {
      for (let c = 0; c < legacy.cols; c += 1) {
        const a = converted.cells[r][c];
        const b = legacy.cells[r][c];
        expect({ r, c, text: a.text, bold: Boolean(a.bold), bg: a.bg, color: a.color, hAlign: a.hAlign, isHeader: a.isHeader }).toEqual({
          r,
          c,
          text: b.text,
          bold: Boolean(b.bold),
          bg: b.bg,
          color: b.color,
          hAlign: b.hAlign,
          isHeader: b.isHeader,
        });
      }
    }
  });
});

describe('tableSnapshotToSheetTable', () => {
  const snapshot: TableSnapshot = {
    rows: 2,
    cols: 2,
    cells: [
      [{ text: 'a', bold: true, align: 'center', strike: true }, { text: 'b' }],
      [{ text: '1', bg: '#aabbcc' }, { text: '2', italic: true, underline: true, color: '#010203' }],
    ],
    merges: [{ startRow: 1, startCol: 0, endRow: 1, endCol: 1 }],
  };

  it('maps flags and marks only the first row as header when asked', () => {
    const withHeader = tableSnapshotToSheetTable(snapshot, true);
    expect(withHeader.cells[0][0]).toMatchObject({ text: 'a', bold: true, hAlign: 'center', strikethrough: true, isHeader: true });
    expect(withHeader.cells[1][0].isHeader).toBeUndefined();
    expect(withHeader.cells[1][1]).toMatchObject({ italic: true, underline: true, color: '#010203' });
    expect(tableSnapshotToSheetTable(snapshot, false).cells[0][0].isHeader).toBeUndefined();
  });

  it('copies the merges instead of sharing them', () => {
    const converted = tableSnapshotToSheetTable(snapshot, false);
    expect(converted.merges).toEqual(snapshot.merges);
    expect(converted.merges[0]).not.toBe(snapshot.merges?.[0]);
  });
});

describe('workbookFromTableSnapshot (plain text loading)', () => {
  it('shows exactly the text it was given: leading zeros, formulas and apostrophes stay text', () => {
    const snapshot: TableSnapshot = {
      rows: 2,
      cols: 3,
      cells: [
        [{ text: '007' }, { text: '=x' }, { text: "'quoted" }],
        [{ text: '1,234' }, { text: '45.5%' }, { text: '한글 텍스트' }],
      ],
    };
    const { workbook, bounds } = workbookFromTableSnapshot(snapshot, labels);
    expect(bounds).toEqual({ rows: 2, cols: 3 });
    const again = tableSnapshotFromWorkbook(workbook, bounds);
    expect(again.cells.map((line) => line.map((cell) => cell.text))).toEqual(snapshot.cells.map((line) => line.map((cell) => cell.text)));
  });

  it('loads styles, widths and merges', () => {
    const snapshot: TableSnapshot = {
      rows: 2,
      cols: 2,
      cells: [
        [{ text: 'h', bold: true, bg: '#e8f5e9', color: '#0f5132', align: 'center' }, { text: '' }],
        [{ text: 'x' }, { text: 'y' }],
      ],
      colWidthsPx: [120, 20],
      merges: [{ startRow: 0, startCol: 0, endRow: 0, endCol: 1 }, { startRow: 1, startCol: 0, endRow: 1, endCol: 0 }],
    };
    const { workbook } = workbookFromTableSnapshot(snapshot, labels);
    const sheet = workbook.sheets[0];
    expect(getCell(sheet, 0, 0)?.style).toMatchObject({ bold: true, bg: '#e8f5e9', color: '#0f5132', hAlign: 'center' });
    expect(sheet.colWidths[0]).toBe(120);
    expect(sheet.colWidths[1]).toBe(40);
    expect(sheet.merges).toEqual([{ startRow: 0, startCol: 0, endRow: 0, endCol: 1 }]);
  });

  it('tolerates a sparse snapshot and limits very long cell text', () => {
    const snapshot = { rows: 2, cols: 2, cells: [[{ text: 'a'.repeat(9000) }]] } as unknown as TableSnapshot;
    const { workbook, bounds } = workbookFromTableSnapshot(snapshot, labels);
    expect(bounds).toEqual({ rows: 2, cols: 2 });
    expect(getCell(workbook.sheets[0], 0, 0)?.raw.length).toBe(5000);
  });
});

describe('plainTextCell', () => {
  it('keeps numbers that format back to the same text numeric', () => {
    expect(plainTextCell('1234').value).toBe(1234);
    expect(plainTextCell('007').value).toBe('007');
    expect(plainTextCell('').value).toBeNull();
    expect(plainTextCell('=SUM(A1)').value).toBe('=SUM(A1)');
  });
});

describe('isTableSnapshotLike', () => {
  it('accepts snapshots and rejects other data', () => {
    expect(isTableSnapshotLike({ rows: 1, cols: 1, cells: [[{ text: 'x' }]] })).toBe(true);
    expect(isTableSnapshotLike(null)).toBe(false);
    expect(isTableSnapshotLike({ kind: 'column', categories: [], series: [] })).toBe(false);
    expect(isTableSnapshotLike('table')).toBe(false);
  });
});
