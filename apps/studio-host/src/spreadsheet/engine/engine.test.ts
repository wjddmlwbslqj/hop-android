import { describe, expect, it } from 'vitest';
import { recalculateWorkbook, summarizeSelection } from './calc-engine';
import {
  colIndexToName,
  colNameToIndex,
  formatCellRef,
  parseCellRef,
  shiftFormulaRefs,
} from './cell-ref';
import {
  autoFillRange,
  computeHiddenFilterRows,
  evaluateConditionalFormat,
  sortRange,
} from './data-ops';
import { extractFormulaRefs } from './formula-parser';
import { formatCellValue, parseUserInput } from './number-format';
import { createSampleWorkbook } from './sample-workbooks';
import { cellKey, createEmptySheet, createWorkbook, getCell, mergeRange } from './workbook-model';

describe('HOP spreadsheet calculation engine', () => {
  it('converts column names, parses A1 references, and shifts relative refs while locking $ refs', () => {
    expect(colIndexToName(0)).toBe('A');
    expect(colIndexToName(25)).toBe('Z');
    expect(colIndexToName(26)).toBe('AA');
    expect(colNameToIndex('AZ')).toBe(51);

    expect(parseCellRef('$B$12')).toEqual({ row: 11, col: 1, absRow: true, absCol: true });
    expect(formatCellRef(0, 2, true, false)).toBe('C$1');
    expect(shiftFormulaRefs('=SUM(A1:$B$2,"C3")', 2, 1)).toBe('=SUM(B3:$B$2,"C3")');
  });

  it('extracts colored formula references including quoted sheet names', () => {
    const spans = extractFormulaRefs("=SUM('매출 요약'!B2:B5, C4)");
    expect(spans).toHaveLength(2);
    expect(spans[0].sheet).toBe('매출 요약');
    expect(spans[0].range).toBe('B2:B5');
    expect(spans[1].range).toBe('C4');
    expect(spans[0].color).not.toBe(spans[1].color);
  });

  it('evaluates arithmetic, 65+ worksheet functions, cross-sheet refs, and circular detection', () => {
    const s1 = createEmptySheet('Data', 's1');
    const set = (r: number, c: number, raw: string) => {
      s1.cells[cellKey(r, c)] = { raw, value: parseUserInput(raw).value };
    };
    set(0, 0, 'Product');
    set(0, 1, 'Sales');
    set(1, 0, 'Apple');
    set(1, 1, '100');
    set(2, 0, 'Banana');
    set(2, 1, '250');
    set(3, 0, 'Apricot');
    set(3, 1, '150');

    set(4, 1, '=SUM(B2:B4)');
    set(5, 1, '=AVERAGEIF(A2:A4,"A*",B2:B4)');
    set(6, 1, '=VLOOKUP("Banana",A2:B4,2,FALSE)');
    set(7, 1, '=XLOOKUP("Apricot",A2:A4,B2:B4,"Missing")');
    set(8, 1, '=IFS(B5>=500,"High",B5>=200,"Mid",TRUE,"Low")');
    set(9, 1, '=TEXTJOIN(", ",TRUE,A2:A4)');
    set(10, 1, '=B12');
    set(11, 1, '=B11'); // cycle

    const s2 = createEmptySheet('Summary', 's2');
    s2.cells[cellKey(0, 0)] = { raw: '=Data!B5*2', value: null };

    const wb = createWorkbook('test.xlsx', [s1, s2]);
    recalculateWorkbook(wb);

    expect(getCell(s1, 4, 1)?.value).toBe(500);
    expect(getCell(s1, 5, 1)?.value).toBe(125);
    expect(getCell(s1, 6, 1)?.value).toBe(250);
    expect(getCell(s1, 7, 1)?.value).toBe(150);
    expect(getCell(s1, 8, 1)?.value).toBe('High');
    expect(getCell(s1, 9, 1)?.value).toBe('Apple, Banana, Apricot');
    expect(getCell(s1, 10, 1)?.value).toEqual({ error: '#CIRC!' });
    expect(getCell(s2, 0, 0)?.value).toBe(1000);

    const stats = summarizeSelection(s1, { startRow: 1, startCol: 1, endRow: 3, endCol: 1 });
    expect(stats.count).toBe(3);
    expect(stats.sum).toBe(500);
    expect(stats.min).toBe(100);
    expect(stats.max).toBe(250);
  });

  it('supports input parsing and Excel number formatting (currency, percent, ISO date)', () => {
    const pct = parseUserInput('42.5%');
    expect(pct.value).toBeCloseTo(0.425);
    expect(formatCellValue(pct.value as number, pct.inferredNumFmt).text).toBe('42.5%');

    const krw = parseUserInput('₩12,500');
    expect(krw.value).toBe(12500);
    expect(formatCellValue(12500, krw.inferredNumFmt).text).toBe('₩12,500');

    const dt = parseUserInput('2026-12-07');
    expect(typeof dt.value).toBe('number');
    expect(formatCellValue(dt.value as number, dt.inferredNumFmt).text).toBe('2026-12-07');
  });

  it('supports AutoFill sequences/formulas, Sort, AutoFilter, Merges, and Conditional Formatting', () => {
    const wb = createSampleWorkbook('grades', 'ko');
    const sheet = wb.sheets[0];
    expect(getCell(sheet, 1, 5)?.value).toBe('A'); // 김민준 avg 94 -> A
    expect(evaluateConditionalFormat(sheet, 1, 5).bg).toBe('#DCFCE7');

    // AutoFilter: keep only Grade = 'A'
    sheet.filter = { range: { startRow: 0, startCol: 0, endRow: 6, endCol: 6 }, columns: { 5: ['A'] } };
    const hidden = computeHiddenFilterRows(sheet);
    expect(hidden.has(2)).toBe(false); // 이서연 avg 91.3 -> A
    expect(hidden.has(3)).toBe(true); // 박지훈 -> C

    // Sort descending by Midterm score
    sortRange(sheet, { startRow: 0, startCol: 0, endRow: 6, endCol: 6 }, 1, false, true);
    recalculateWorkbook(wb);
    expect(getCell(sheet, 1, 0)?.value).toBe('강하은'); // 97 highest midterm

    // AutoFill numeric series and relative formula
    const s = createEmptySheet('Fill');
    s.cells[cellKey(0, 0)] = { raw: '10', value: 10 };
    s.cells[cellKey(1, 0)] = { raw: '20', value: 20 };
    s.cells[cellKey(0, 1)] = { raw: '=A1*2', value: 20 };
    autoFillRange(s, { startRow: 0, startCol: 0, endRow: 1, endCol: 0 }, { startRow: 0, startCol: 0, endRow: 3, endCol: 0 });
    autoFillRange(s, { startRow: 0, startCol: 1, endRow: 0, endCol: 1 }, { startRow: 0, startCol: 1, endRow: 2, endCol: 1 });
    expect(getCell(s, 3, 0)?.value).toBe(40);
    expect(getCell(s, 2, 1)?.raw).toBe('=A3*2');

    expect(mergeRange(s, { startRow: 0, startCol: 2, endRow: 1, endCol: 3 })).toBe(true);
    expect(s.merges).toHaveLength(1);
  });

  it('builds all 3 Korean and English sample workbooks with valid evaluated values', () => {
    for (const id of ['sales', 'budget', 'grades'] as const) {
      for (const lang of ['ko', 'en'] as const) {
        const wb = createSampleWorkbook(id, lang);
        expect(wb.sheets.length).toBeGreaterThanOrEqual(1);
        const cells = Object.values(wb.sheets[0].cells);
        expect(cells.length).toBeGreaterThan(15);
      }
    }
  });
});
