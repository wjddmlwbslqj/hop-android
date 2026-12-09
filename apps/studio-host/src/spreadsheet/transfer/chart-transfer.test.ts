import { describe, expect, it } from 'vitest';
import { createSampleWorkbook } from '../engine/sample-workbooks';
import { recalculateWorkbook } from '../engine/calc-engine';
import type { RangeCoord } from '../engine/cell-ref';
import type { ChartSpec as SheetChart } from '../engine/workbook-model';
import { sheetFromRows, workbookOf } from '../test-support/grid-fixtures';
import { buildChartTransfer, buildRenderChartSpec, pickChartSource, suggestChartRange, toHubChartTransfer } from './chart-transfer';

const cell = (row: number, col: number): RangeCoord => ({ startRow: row, startCol: col, endRow: row, endCol: col });
const chart = (patch: Partial<SheetChart> = {}): SheetChart => ({
  id: 'c1', type: 'column', title: 'T', dataRange: 'A1:B4', x: 0, y: 0, width: 400, height: 220, ...patch,
});
const table = () => [['Name', 'Qty', 'Cost'], ['a', 1, 10], ['b', 2, 20], ['c', 3, 30]];

describe('buildRenderChartSpec', () => {
  it('derives categories and series from the range', () => {
    const wb = workbookOf(sheetFromRows(table()));
    const spec = buildRenderChartSpec(wb, 0, chart({ dataRange: 'A1:C4' }));
    expect(spec.kind).toBe('column');
    expect(spec.categories).toEqual(['a', 'b', 'c']);
    expect(spec.series.map((s) => [s.name, s.values])).toEqual([['Qty', [1, 2, 3]], ['Cost', [10, 20, 30]]]);
    expect(spec.legend).toBe(true);
  });

  it('numbers the categories of a single numeric column 1..n', () => {
    const wb = workbookOf(sheetFromRows([[5], [6], [7]]));
    const spec = buildRenderChartSpec(wb, 0, chart({ dataRange: 'A1:A3' }));
    expect(spec.categories).toEqual(['1', '2', '3']);
    expect(spec.series[0].values).toEqual([5, 6, 7]);
  });

  it('honours showLegend=false and every sheet chart type', () => {
    const wb = workbookOf(sheetFromRows(table()));
    expect(buildRenderChartSpec(wb, 0, chart({ showLegend: false })).legend).toBe(false);
    for (const type of ['column', 'bar', 'line', 'area', 'pie', 'doughnut'] as const) {
      expect(buildRenderChartSpec(wb, 0, chart({ type })).kind).toBe(type);
    }
  });

  it('renders imported charts whose series live on another sheet', () => {
    const data = sheetFromRows([['Month', 'Sales'], ['Jan', 10], ['Feb', 20], ['Mar', 30]], 'Data');
    const host = sheetFromRows([[null]], 'Host');
    const wb = workbookOf(host, data);
    const imported = chart({
      dataRange: '',
      series: [{ nameRef: 'Data!$B$1', catRef: 'Data!$A$2:$A$4', valRef: 'Data!$B$2:$B$4', color: '#ff0000' }],
    });
    const spec = buildRenderChartSpec(wb, 0, imported);
    expect(spec.categories).toEqual(['Jan', 'Feb', 'Mar']);
    expect(spec.series).toEqual([{ name: 'Sales', values: [10, 20, 30], color: '#ff0000' }]);
  });

  it('falls back to cached literal values when the referenced sheet is missing', () => {
    const wb = workbookOf(sheetFromRows([[null]], 'Host'));
    const spec = buildRenderChartSpec(wb, 0, chart({
      dataRange: '',
      series: [{ name: 'Cached', valRef: 'Gone!$B$2:$B$3', values: [4, null], categories: ['x', 'y'] }],
    }));
    expect(spec.categories).toEqual(['x', 'y']);
    expect(spec.series[0]).toMatchObject({ name: 'Cached', values: [4, 0] });
  });

  it('survives a hostile data range', () => {
    const wb = workbookOf(sheetFromRows(table()));
    expect(buildRenderChartSpec(wb, 0, chart({ dataRange: '###' })).series).toEqual([]);
  });
});

describe('suggestChartRange', () => {
  it('grows a single cell to the numeric table and skips title rows', () => {
    const sheet = sheetFromRows([['Quarterly', null, null], ...table()]);
    expect(suggestChartRange(sheet, cell(3, 1))).toEqual({ startRow: 1, startCol: 0, endRow: 4, endCol: 2 });
  });

  it('returns null without numbers', () => {
    expect(suggestChartRange(sheetFromRows([['a', 'b'], ['c', 'd']]), cell(0, 0))).toBeNull();
    expect(suggestChartRange(sheetFromRows([[null]]), cell(5, 5))).toBeNull();
  });

  it('keeps an explicit multi-cell selection', () => {
    const sheet = sheetFromRows(table());
    const picked = { startRow: 0, startCol: 0, endRow: 2, endCol: 1 };
    expect(suggestChartRange(sheet, picked)).toEqual(picked);
  });
});

describe('pickChartSource', () => {
  it('prefers the selected chart, then a chart over the selection, then a new range, then the last chart', () => {
    const sheet = sheetFromRows(table());
    sheet.charts = [chart({ id: 'a', dataRange: 'A1:B4' }), chart({ id: 'b', dataRange: 'E1:F4' })];
    expect(pickChartSource(sheet, cell(0, 0), 'b')).toMatchObject({ kind: 'chart', chart: { id: 'b' } });
    expect(pickChartSource(sheet, cell(1, 1), null)).toMatchObject({ kind: 'chart', chart: { id: 'a' } });
    expect(pickChartSource(sheet, cell(1, 2), null)).toMatchObject({ kind: 'range' });
    expect(pickChartSource(sheetFromRows([[null]]), cell(0, 0), null)).toBeNull();
    const textOnly = sheetFromRows([['x']]);
    textOnly.charts = [chart({ id: 'z' })];
    expect(pickChartSource(textOnly, cell(0, 0), 'gone')).toMatchObject({ kind: 'chart', chart: { id: 'z' } });
  });
});

describe('buildChartTransfer', () => {
  it('flags a range longer than the category cap so the receiver can tell the user (jr-05)', () => {
    const rows = [['k', 'v'], ...Array.from({ length: 200 }, (_v, i) => [`r${i}`, i])];
    const wb = workbookOf(sheetFromRows(rows, 'Long'));
    const result = buildChartTransfer({ workbook: wb, sheetIndex: 0, selection: cell(0, 0), selectedChartId: null, adHocType: 'line' })!;
    expect(result.spec.categories).toHaveLength(120);
    expect(result.truncated).toEqual({ categories: 120 });
    expect(toHubChartTransfer(result).truncated).toEqual({ categories: 120 });
    const small = buildChartTransfer({ workbook: workbookOf(sheetFromRows(table())), sheetIndex: 0, selection: cell(0, 0), selectedChartId: null, adHocType: 'line' })!;
    expect(small.truncated).toBeUndefined();
  });

  it('builds an ad-hoc chart of the chosen kind from the selected range', () => {
    const wb = workbookOf(sheetFromRows(table(), 'Data'));
    const result = buildChartTransfer({
      workbook: wb, sheetIndex: 0, selection: cell(2, 2), selectedChartId: null, adHocType: 'line',
    })!;
    expect(result.adHoc).toBe(true);
    expect(result.spec.kind).toBe('line');
    expect(result.spec.categories).toEqual(['a', 'b', 'c']);
    expect(result.sourceLabel).toBe('Data (A1:C4)');
  });

  it('sends the selected sheet chart as it is drawn (kind, title, legend)', () => {
    const wb = workbookOf(sheetFromRows(table()));
    wb.sheets[0].charts = [chart({ id: 'k', type: 'pie', title: 'Share', dataRange: 'A1:B4', showLegend: false })];
    const result = buildChartTransfer({
      workbook: wb, sheetIndex: 0, selection: cell(9, 9), selectedChartId: 'k', adHocType: 'column',
    })!;
    expect(result).toMatchObject({ adHoc: false, chartId: 'k', sourceLabel: 'Share' });
    expect(result.spec).toMatchObject({ kind: 'pie', title: 'Share', legend: false });
    const hub = toHubChartTransfer(result);
    expect(hub.spec).toMatchObject({ kind: 'pie', showLegend: false, legend: false });
    expect(hub.spec.series[0].values).toEqual([1, 2, 3]);
  });

  it('returns null for an empty selection on an empty sheet', () => {
    const wb = workbookOf(sheetFromRows([[null]]));
    expect(buildChartTransfer({ workbook: wb, sheetIndex: 0, selection: cell(0, 0), selectedChartId: null, adHocType: 'column' })).toBeNull();
  });

  it('works on the sales sample: 4 categories x 4 series', () => {
    const wb = createSampleWorkbook('sales', 'en');
    recalculateWorkbook(wb);
    const result = buildChartTransfer({
      workbook: wb, sheetIndex: 0, selection: cell(3, 2), selectedChartId: null, adHocType: 'column',
    })!;
    expect(result).not.toBeNull();
    expect(result.spec.series.length).toBeGreaterThanOrEqual(4);
  });
});
