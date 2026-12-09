import { describe, expect, it } from 'vitest';
import type { RangeCoord } from '../engine/cell-ref';
import { createSampleWorkbook } from '../engine/sample-workbooks';
import { cellKey, createEmptySheet, type ChartSpec, type Workbook } from '../engine/workbook-model';
import { sheetFromRows, workbookOf } from '../test-support/grid-fixtures';
import { computeSelectionStats, computeWorkbookStats } from './workbook-stats';

const rc = (startRow: number, startCol: number, endRow: number, endCol: number): RangeCoord => ({
  startRow,
  startCol,
  endRow,
  endCol,
});

const chart = (id: string): ChartSpec => ({
  id, type: 'column', title: id, dataRange: 'A1:B2', x: 0, y: 0, width: 100, height: 100,
});

describe('computeWorkbookStats', () => {
  it('counts sheets, cells, formulas and charts on the sales sample', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    const stats = computeWorkbookStats(wb);
    expect(stats.sheets).toBe(2);
    expect(stats.usedCells).toBe(43 + 6);
    expect(stats.formulaCells).toBe(14 + 2);
    expect(stats.errorCells).toBe(0);
    expect(stats.charts).toBe(1);
    expect(stats.perSheet.map((s) => s.name)).toEqual(['매출 요약', '목표 비교']);
    expect(stats.perSheet[0]).toMatchObject({ usedCells: 43, formulaCells: 14, charts: 1, usedRangeLabel: 'A1:F8' });
    expect(stats.activeSheet?.name).toBe('매출 요약');
    expect(stats.numericCells + stats.textCells).toBe(stats.usedCells);
  });

  it('handles an empty workbook and an empty sheet', () => {
    const empty = workbookOf(createEmptySheet('E', 'e'));
    expect(computeWorkbookStats(empty)).toMatchObject({
      sheets: 1, usedCells: 0, formulaCells: 0, charts: 0, mergedAreas: 0, commentCells: 0,
      activeSheet: { usedRange: null, usedRangeLabel: '' },
    });
    expect(computeWorkbookStats({ title: 't', sheets: [], activeSheetIndex: 0 }).activeSheet).toBeNull();
  });

  it('counts error results and ignores style-only cells', () => {
    const sheet = sheetFromRows([['=1/0', '=SQRT(-1)', 'ok', '=2+2']]);
    sheet.cells[cellKey(5, 5)] = { raw: '', value: null, style: { bg: '#fff' } };
    const stats = computeWorkbookStats(workbookOf(sheet));
    expect(stats.usedCells).toBe(4);
    expect(stats.formulaCells).toBe(3);
    expect(stats.errorCells).toBe(2);
    expect(stats.numericCells).toBe(1);
    expect(stats.textCells).toBe(1);
  });

  it('reads charts defensively: missing arrays, malformed entries and an optional workbook list', () => {
    const wb = workbookOf(sheetFromRows([['a']], 'A'), sheetFromRows([['b']], 'B'));
    wb.sheets[0].charts.push(chart('c1'), chart('c2'));
    expect(computeWorkbookStats(wb).charts).toBe(2);
    (wb.sheets[1] as unknown as { charts?: unknown }).charts = undefined;
    expect(computeWorkbookStats(wb).charts).toBe(2);
    (wb as unknown as { charts: unknown }).charts = [chart('c2'), chart('c3'), null];
    expect(computeWorkbookStats(wb).charts).toBe(4); // c3 and the id-less entry are extra, c2 is a duplicate
    (wb as unknown as { charts: unknown }).charts = 'nope';
    expect(computeWorkbookStats(wb).charts).toBe(2);
  });

  it('counts merges, conditional rules and notes', () => {
    const sheet = sheetFromRows([['a', 'b'], ['c', 'd']]);
    sheet.merges.push(rc(0, 0, 0, 1));
    sheet.conditionalRules.push({ id: 'r', kind: 'dataBar', range: rc(0, 0, 1, 1) });
    sheet.cells[cellKey(1, 1)].note = 'memo';
    expect(computeWorkbookStats(workbookOf(sheet))).toMatchObject({ mergedAreas: 1, conditionalRules: 1, commentCells: 1 });
  });
});

describe('computeSelectionStats', () => {
  const wb = createSampleWorkbook('sales', 'ko');

  it('matches the status-bar numbers for a numeric block', () => {
    const s = computeSelectionStats(wb, rc(2, 1, 5, 1)); // B3:B6
    expect(s).toMatchObject({
      count: 4, numericCount: 4, sum: 1840000 + 1260000 + 980000 + 640000, min: 640000, max: 1840000, address: 'B3:B6', hiddenRows: 0,
    });
    expect(s.avg).toBe(s.sum / 4);
  });

  it('counts text but aggregates numbers only, and reports null avg without numbers', () => {
    const mixed = computeSelectionStats(wb, rc(1, 0, 3, 1));
    expect(mixed.count).toBe(6);
    expect(mixed.numericCount).toBe(2);
    const text = computeSelectionStats(wb, rc(2, 0, 5, 0));
    expect(text).toMatchObject({ count: 4, numericCount: 0, sum: 0, avg: null, min: null, max: null });
  });

  it('counts errors as cells but not as numbers', () => {
    const e = workbookOf(sheetFromRows([['=1/0', 5, 'x']]));
    expect(computeSelectionStats(e, rc(0, 0, 0, 2))).toMatchObject({ count: 3, numericCount: 1, sum: 5, avg: 5 });
  });

  it('excludes filter-hidden rows', () => {
    const sheet = sheetFromRows([['h', 'n'], ['a', 10], ['b', 20], ['c', 30]]);
    sheet.filter = { range: rc(0, 0, 3, 1), columns: { 0: ['a', 'c'] } };
    const s = computeSelectionStats(workbookOf(sheet), rc(1, 1, 3, 1));
    expect(s).toMatchObject({ count: 2, sum: 40, avg: 20, min: 10, max: 30, hiddenRows: 1 });
  });

  it('normalizes reversed ranges, picks the sheet, and clamps to content (cheap select-all)', () => {
    expect(computeSelectionStats(wb, rc(5, 1, 2, 1)).address).toBe('B3:B6');
    const second = computeSelectionStats(wb, rc(0, 0, 2, 1), 1);
    expect(second.count).toBe(6);
    const started = Date.now();
    const all = computeSelectionStats(wb, rc(0, 0, 1_048_575, 16_383));
    expect(Date.now() - started).toBeLessThan(500);
    expect(all.address).toBe('A1:F8');
    expect(all.count).toBe(43);
  });

  it('rounds floating point noise and handles empty or missing sheets', () => {
    const noise = workbookOf(sheetFromRows([[0.1, 0.2]]));
    expect(computeSelectionStats(noise, rc(0, 0, 0, 1)).sum).toBe(0.3);
    const blank = workbookOf(createEmptySheet('E', 'e'));
    expect(computeSelectionStats(blank, rc(0, 0, 4, 4))).toMatchObject({ count: 0, avg: null, address: 'A1:E5' });
    expect(computeSelectionStats(wb, rc(0, 0, 1, 1), 9)).toMatchObject({ count: 0, numericCount: 0 });
  });

  it('works on a minimal 1x1 selection of a number', () => {
    const one: Workbook = workbookOf(sheetFromRows([[42]]));
    expect(computeSelectionStats(one, rc(0, 0, 0, 0))).toMatchObject({ count: 1, numericCount: 1, sum: 42, avg: 42, min: 42, max: 42, address: 'A1' });
  });
});
