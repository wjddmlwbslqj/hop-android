import { describe, expect, it } from 'vitest';
import { setLocale } from '@/upstream/i18n';
import { t } from '../../hop-i18n';
import type { RangeCoord } from '../../spreadsheet/engine/cell-ref';
import { createSampleWorkbook } from '../../spreadsheet/engine/sample-workbooks';
import type { Workbook } from '../../spreadsheet/engine/workbook-model';
import { sheetFromRows, workbookOf } from '../../spreadsheet/test-support/grid-fixtures';
import { computeSelectionStats, computeWorkbookStats } from '../../spreadsheet/stats/workbook-stats';
import type { SheetStats } from '../../spreadsheet/ui/sheet-host-types';
import { formatStatNumber } from './sheet-stats-rows';
import { buildSheetStatsView } from './sheet-stats-view';

const rc = (startRow: number, startCol: number, endRow: number, endCol: number): RangeCoord => ({ startRow, startCol, endRow, endCol });

function statsOf(workbook: Workbook, range: RangeCoord, sheetIndex = 0): SheetStats {
  return {
    sheetIndex,
    sheetName: workbook.sheets[sheetIndex].name,
    workbook: computeWorkbookStats(workbook),
    selection: computeSelectionStats(workbook, range, sheetIndex),
  };
}

const value = (rows: { label: string; value: string }[], label: string) => rows.find((row) => row.label === label)?.value;

describe('buildSheetStatsView: the popup shows exactly what getStats() says', () => {
  it('workbook block: every number equals the controller numbers, formatted for the locale', () => {
    setLocale('en');
    const wb = createSampleWorkbook('sales', 'en');
    const stats = statsOf(wb, rc(2, 1, 5, 1));
    const view = buildSheetStatsView(stats, t, 'en');
    expect(value(view.workbook, t('hop.sheetView.statSheets'))).toBe(formatStatNumber(stats.workbook.sheets, 'en'));
    expect(value(view.workbook, t('hop.sheetView.statUsedCells'))).toBe(formatStatNumber(stats.workbook.usedCells, 'en'));
    expect(value(view.workbook, t('hop.sheetView.statFormulaCells'))).toBe(formatStatNumber(stats.workbook.formulaCells, 'en'));
    expect(value(view.workbook, t('hop.sheetView.statCharts'))).toBe(formatStatNumber(stats.workbook.charts, 'en'));
    expect(stats.workbook.formulaCells).toBeGreaterThan(0);
  });

  it('selection block: count, sum, average, min and max of the selection', () => {
    setLocale('en');
    const wb = createSampleWorkbook('sales', 'en');
    const stats = statsOf(wb, rc(2, 1, 5, 1));
    const view = buildSheetStatsView(stats, t, 'en');
    expect(view.selectionHeading).toBe(t('hop.sheetView.statSelection', { address: stats.selection.address }));
    expect(value(view.selection, t('hop.sheetView.statSum'))).toBe(formatStatNumber(stats.selection.sum, 'en'));
    expect(value(view.selection, t('hop.sheetView.statAverage'))).toBe(formatStatNumber(stats.selection.avg ?? 0, 'en'));
    expect(value(view.selection, t('hop.sheetView.statMin'))).toBe(formatStatNumber(stats.selection.min ?? 0, 'en'));
    expect(value(view.selection, t('hop.sheetView.statMax'))).toBe(formatStatNumber(stats.selection.max ?? 0, 'en'));
    expect(value(view.selection, t('hop.sheetView.statSelectionCells'))).toBe(formatStatNumber(stats.selection.count, 'en'));
    expect(view.workbook.every((row) => row.group === 'workbook')).toBe(true);
    expect(view.selection.every((row) => row.group === 'selection')).toBe(true);
  });

  it('error cells show only when there are any (formula errors count)', () => {
    setLocale('en');
    const clean = buildSheetStatsView(statsOf(workbookOf(sheetFromRows([['a', 1]])), rc(0, 0, 0, 1)), t, 'en');
    expect(value(clean.workbook, t('hop.sheetView.statErrorCells'))).toBeUndefined();
    const broken = workbookOf(sheetFromRows([[1, 0, '=A1/B1']]));
    const stats = statsOf(broken, rc(0, 0, 0, 2));
    // `computeWorkbookStats` reads stored values; recalculation belongs to the host
    const view = buildSheetStatsView({ ...stats, workbook: { ...stats.workbook, errorCells: 2 } }, t, 'en');
    expect(value(view.workbook, t('hop.sheetView.statErrorCells'))).toBe('2');
  });

  it('a selection of text only has no sum / average rows', () => {
    setLocale('en');
    const view = buildSheetStatsView(statsOf(workbookOf(sheetFromRows([['a', 'b'], ['c', 'd']])), rc(0, 0, 1, 1)), t, 'en');
    expect(value(view.selection, t('hop.sheetView.statSum'))).toBeUndefined();
    expect(value(view.selection, t('hop.sheetView.statSelectionCells'))).toBe('4');
  });

  it('hidden rows are reported only when a filter hides some', () => {
    setLocale('en');
    const stats = statsOf(workbookOf(sheetFromRows([[1], [2], [3]])), rc(0, 0, 2, 0));
    const withHidden = buildSheetStatsView({ ...stats, selection: { ...stats.selection, hiddenRows: 1 } }, t, 'en');
    expect(value(withHidden.selection, t('hop.sheetView.statHiddenRows'))).toBe('1');
    expect(value(buildSheetStatsView(stats, t, 'en').selection, t('hop.sheetView.statHiddenRows'))).toBeUndefined();
  });

  it('per-sheet table: one row per sheet with the active one marked, none for a single sheet', () => {
    setLocale('en');
    const wb = createSampleWorkbook('sales', 'en');
    const stats = statsOf(wb, rc(0, 0, 0, 0), 1);
    const view = buildSheetStatsView(stats, t, 'en');
    expect(view.sheets).toHaveLength(wb.sheets.length);
    expect(view.sheets.map((s) => s.active)).toEqual(wb.sheets.map((_, i) => i === 1));
    expect(view.sheets[0]).toMatchObject({
      name: wb.sheets[0].name,
      used: formatStatNumber(stats.workbook.perSheet[0].usedCells, 'en'),
      formulas: formatStatNumber(stats.workbook.perSheet[0].formulaCells, 'en'),
      charts: formatStatNumber(stats.workbook.perSheet[0].charts, 'en'),
    });
    expect(view.activeSheet).toBe(t('hop.sheetInsights.statsActiveSheet', { name: wb.sheets[1].name }));
    expect(buildSheetStatsView(statsOf(workbookOf(sheetFromRows([[1]])), rc(0, 0, 0, 0)), t, 'en').sheets).toEqual([]);
  });

  it('hostile sheet names stay plain data (markup is never interpreted by the view model)', () => {
    setLocale('en');
    const wb = workbookOf(sheetFromRows([[1]]), sheetFromRows([[2]]));
    wb.sheets[0].name = '<img src=x onerror=alert(1)>';
    wb.sheets[1].name = 'a'.repeat(200);
    const view = buildSheetStatsView(statsOf(wb, rc(0, 0, 0, 0)), t, 'en');
    expect(view.sheets[0].name).toBe('<img src=x onerror=alert(1)>');
    expect(view.sheets[1].name).toHaveLength(200);
  });

  it('formats numbers for the Korean locale too', () => {
    setLocale('ko');
    const wb = createSampleWorkbook('sales', 'ko');
    const stats = statsOf(wb, rc(2, 1, 5, 1));
    const view = buildSheetStatsView(stats, t, 'ko');
    expect(value(view.selection, t('hop.sheetView.statSum'))).toBe(formatStatNumber(stats.selection.sum, 'ko'));
    expect(view.title).toBe('시트 통계');
    setLocale('ko');
  });
});
