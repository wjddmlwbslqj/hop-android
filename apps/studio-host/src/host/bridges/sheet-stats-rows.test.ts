import { describe, expect, it } from 'vitest';
import { t } from '../../hop-i18n';
import type { RangeCoord } from '../../spreadsheet/engine/cell-ref';
import { createSampleWorkbook } from '../../spreadsheet/engine/sample-workbooks';
import type { Workbook } from '../../spreadsheet/engine/workbook-model';
import { sheetFromRows, workbookOf } from '../../spreadsheet/test-support/grid-fixtures';
import { computeSelectionStats, computeWorkbookStats } from '../../spreadsheet/stats/workbook-stats';
import type { SheetStats } from '../../spreadsheet/ui/sheet-host-types';
import { buildSheetStatsPanel, formatStatNumber, type StatsTranslate } from './sheet-stats-rows';

const rc = (startRow: number, startCol: number, endRow: number, endCol: number): RangeCoord => ({
  startRow,
  startCol,
  endRow,
  endCol,
});

function statsOf(workbook: Workbook, range: RangeCoord): SheetStats {
  return {
    sheetIndex: 0,
    sheetName: workbook.sheets[0].name,
    workbook: computeWorkbookStats(workbook),
    selection: computeSelectionStats(workbook, range, 0),
  };
}

/** Echoes the key (and params) so the tests see exactly which rows were produced. */
const echo: StatsTranslate = (key, params) => (params ? `${key}${JSON.stringify(params)}` : key);

const valueOf = (rows: { label: string; value: string }[], key: string) => rows.find((row) => row.label === key)?.value;

describe('buildSheetStatsPanel', () => {
  it('lists the workbook counters, then the selection block with sum, average, min and max', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    const panel = buildSheetStatsPanel(statsOf(wb, rc(2, 1, 5, 1)), echo, 'en');
    expect(panel.title).toBe('hop.sheetView.statsTitle');
    expect(panel.selectionHeading).toBe('hop.sheetView.statSelection{"address":"B3:B6"}');
    expect(valueOf(panel.rows, 'hop.sheetView.statSheets')).toBe('2');
    expect(valueOf(panel.rows, 'hop.sheetView.statUsedCells')).toBe('49');
    expect(valueOf(panel.rows, 'hop.sheetView.statFormulaCells')).toBe('16');
    expect(valueOf(panel.rows, 'hop.sheetView.statCharts')).toBe('1');
    expect(valueOf(panel.rows, 'hop.sheetView.statSelectionCells')).toBe('4');
    expect(valueOf(panel.rows, 'hop.sheetView.statSelectionNumbers')).toBe('4');
    expect(valueOf(panel.rows, 'hop.sheetView.statSum')).toBe('4,720,000');
    expect(valueOf(panel.rows, 'hop.sheetView.statAverage')).toBe('1,180,000');
    expect(valueOf(panel.rows, 'hop.sheetView.statMin')).toBe('640,000');
    expect(valueOf(panel.rows, 'hop.sheetView.statMax')).toBe('1,840,000');
  });

  it('keeps the workbook rows ahead of the selection rows', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    const groups = buildSheetStatsPanel(statsOf(wb, rc(2, 1, 5, 1)), echo).rows.map((row) => row.group);
    const firstSelection = groups.indexOf('selection');
    expect(firstSelection).toBeGreaterThan(0);
    expect(groups.slice(0, firstSelection).every((g) => g === 'workbook')).toBe(true);
    expect(groups.slice(firstSelection).every((g) => g === 'selection')).toBe(true);
  });

  it('omits error cells when there are none and shows them when there are', () => {
    const clean = workbookOf(sheetFromRows([['a', 1]]));
    expect(valueOf(buildSheetStatsPanel(statsOf(clean, rc(0, 0, 0, 1)), echo).rows, 'hop.sheetView.statErrorCells')).toBeUndefined();
    const broken = workbookOf(sheetFromRows([['=1/0', 'x']]));
    expect(valueOf(buildSheetStatsPanel(statsOf(broken, rc(0, 0, 0, 1)), echo).rows, 'hop.sheetView.statErrorCells')).toBe('1');
  });

  it('drops the numeric rows for a text-only selection but still counts the cells', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    const labels = buildSheetStatsPanel(statsOf(wb, rc(2, 0, 5, 0)), echo).rows.map((row) => row.label);
    expect(labels).toContain('hop.sheetView.statSelectionCells');
    for (const key of ['statSelectionNumbers', 'statSum', 'statAverage', 'statMin', 'statMax']) {
      expect(labels).not.toContain(`hop.sheetView.${key}`);
    }
  });

  it('reports rows hidden by a filter and aggregates only the visible ones', () => {
    const sheet = sheetFromRows([['h', 'n'], ['a', 10], ['b', 20], ['c', 30]]);
    sheet.filter = { range: rc(0, 0, 3, 1), columns: { 0: ['a', 'c'] } };
    const panel = buildSheetStatsPanel(statsOf(workbookOf(sheet), rc(1, 1, 3, 1)), echo);
    expect(valueOf(panel.rows, 'hop.sheetView.statHiddenRows')).toBe('1');
    expect(valueOf(panel.rows, 'hop.sheetView.statSum')).toBe('40');
  });

  it('does not list hidden rows when the filter hides none', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    expect(valueOf(buildSheetStatsPanel(statsOf(wb, rc(2, 1, 5, 1)), echo).rows, 'hop.sheetView.statHiddenRows')).toBeUndefined();
  });

  it('handles an empty selection without numeric rows', () => {
    const empty = workbookOf(sheetFromRows([['']]));
    const panel = buildSheetStatsPanel(statsOf(empty, rc(0, 0, 3, 3)), echo);
    expect(valueOf(panel.rows, 'hop.sheetView.statSelectionCells')).toBe('0');
    expect(valueOf(panel.rows, 'hop.sheetView.statSum')).toBeUndefined();
  });

  it('resolves every label through the real catalogs', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    const translate: StatsTranslate = (key, params) => t(key as never, params as never);
    const panel = buildSheetStatsPanel(statsOf(wb, rc(2, 1, 5, 1)), translate, 'en');
    expect(panel.title).not.toContain('hop.sheetView');
    expect(panel.selectionHeading).toContain('B3:B6');
    for (const row of panel.rows) {
      expect(row.label).not.toContain('hop.sheetView');
      expect(row.label.length).toBeGreaterThan(0);
    }
  });
});

describe('formatStatNumber', () => {
  it('groups digits per locale', () => {
    expect(formatStatNumber(1234567.891, 'en')).toBe('1,234,567.891');
    expect(formatStatNumber(1234567.891, 'de')).toBe('1.234.567,891');
  });

  it('trims floating point noise to six fraction digits', () => {
    expect(formatStatNumber(0.1 + 0.2, 'en')).toBe('0.3');
    expect(formatStatNumber(1 / 3, 'en')).toBe('0.333333');
  });

  it('passes non-finite values through instead of throwing', () => {
    expect(formatStatNumber(Number.NaN, 'en')).toBe('NaN');
    expect(formatStatNumber(Number.POSITIVE_INFINITY, 'en')).toBe('Infinity');
  });
});
