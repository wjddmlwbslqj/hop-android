import { describe, expect, it } from 'vitest';
import { recalculateWorkbook } from '../engine/calc-engine';
import { cellKey, createEmptySheet, createWorkbook, getCell } from '../engine/workbook-model';
import {
  DEFAULT_CHART_LIMITS,
  chartBoundsFor,
  chartEditorLimits,
  extractChartSpec,
  resolveChartLimits,
  sampleChartSpec,
  workbookFromChartSpec,
  type ChartExtractOptions,
} from './chart-data';
import { SheetEditorState } from './editor-state';

const labels = {
  series: (n: number) => `Series ${n}`,
  category: (n: number) => `Item ${n}`,
};

function options(over: Partial<ChartExtractOptions> = {}): ChartExtractOptions {
  return { orientation: 'columns', kind: 'column', title: '', legend: true, labels, limits: DEFAULT_CHART_LIMITS, ...over };
}

/** Rows of strings -> a recalculated sheet through the same write path as typing. */
function sheetOf(rows: string[][]) {
  const workbook = createWorkbook('c.xlsx', [createEmptySheet('S', 's')]);
  const state = new SheetEditorState(workbook, { rows: rows.length, cols: Math.max(...rows.map((r) => r.length)) }, { maxRows: 100, maxCols: 30 });
  rows.forEach((line, r) => line.forEach((text, c) => state.writeCell(r, c, text)));
  state.recalc();
  return { sheet: state.sheet, bounds: state.bounds };
}

describe('extractChartSpec columns orientation', () => {
  it('reads first row as series names and first column as categories', () => {
    const { sheet, bounds } = sheetOf([
      ['', 'Sales', 'Cost'],
      ['Q1', '10', '4'],
      ['Q2', '20', '6'],
    ]);
    const result = extractChartSpec(sheet, bounds, options({ title: 'T' }));
    expect(result.spec.categories).toEqual(['Q1', 'Q2']);
    expect(result.spec.series.map((s) => s.name)).toEqual(['Sales', 'Cost']);
    expect(result.spec.series.map((s) => s.values)).toEqual([
      [10, 20],
      [4, 6],
    ]);
    expect(result.spec.title).toBe('T');
    expect(result.issues).toEqual([]);
    expect(result.numericCells).toBe(4);
  });

  it('supports Korean headers and category labels', () => {
    const { sheet, bounds } = sheetOf([
      ['구분', '매출', '비용'],
      ['1분기', '100', '40'],
      ['2분기', '150', '60'],
    ]);
    const result = extractChartSpec(sheet, bounds, options());
    expect(result.spec.categories).toEqual(['1분기', '2분기']);
    expect(result.spec.series.map((s) => s.name)).toEqual(['매출', '비용']);
  });

  it('keeps negatives and decimals', () => {
    const { sheet, bounds } = sheetOf([
      ['', 'A'],
      ['x', '-5'],
      ['y', '2.5'],
    ]);
    expect(extractChartSpec(sheet, bounds, options()).spec.series[0].values).toEqual([-5, 2.5]);
  });

  it('treats blanks as 0 without an issue and reports non-numeric text', () => {
    const { sheet, bounds } = sheetOf([
      ['', 'A'],
      ['x', ''],
      ['y', 'abc'],
      ['z', '7'],
    ]);
    const result = extractChartSpec(sheet, bounds, options());
    expect(result.spec.series[0].values).toEqual([0, 0, 7]);
    expect(result.issues).toEqual([{ code: 'non-numeric-cells', blocking: false, count: 1 }]);
  });

  it('generates names for missing headers and labels', () => {
    const { sheet, bounds } = sheetOf([
      ['', '', ''],
      ['', '1', '2'],
      ['', '3', '4'],
    ]);
    const result = extractChartSpec(sheet, bounds, options());
    expect(result.spec.categories).toEqual(['Item 1', 'Item 2']);
    expect(result.spec.series.map((s) => s.name)).toEqual(['Series 1', 'Series 2']);
  });

  it('ignores trailing empty series and categories', () => {
    const { sheet, bounds } = sheetOf([
      ['', 'A', '', ''],
      ['x', '1', '', ''],
      ['', '', '', ''],
      ['', '', '', ''],
    ]);
    const result = extractChartSpec(sheet, bounds, options());
    expect(result.seriesCount).toBe(1);
    expect(result.categoryCount).toBe(1);
    expect(result.issues).toEqual([]);
  });

  it('reports no numeric data as a blocking issue', () => {
    const { sheet, bounds } = sheetOf([
      ['', 'A'],
      ['x', 'text'],
    ]);
    const codes = extractChartSpec(sheet, bounds, options()).issues.map((i) => [i.code, i.blocking]);
    expect(codes).toContainEqual(['no-numeric-data', true]);
    const empty = sheetOf([['', ''], ['', '']]);
    expect(extractChartSpec(empty.sheet, empty.bounds, options()).issues.some((i) => i.blocking)).toBe(true);
  });

  it('resolves formulas to their values', () => {
    const { sheet, bounds } = sheetOf([
      ['', 'Total'],
      ['a', '=1+2'],
      ['b', '=SUM(B2:B2)*2'],
      ['c', '=B2+B3'],
    ]);
    expect(extractChartSpec(sheet, bounds, options()).spec.series[0].values).toEqual([3, 6, 9]);
  });

  it('treats a formula error as non-numeric', () => {
    const { sheet, bounds } = sheetOf([
      ['', 'A'],
      ['x', '=1/0'],
      ['y', '4'],
    ]);
    const result = extractChartSpec(sheet, bounds, options());
    expect(result.spec.series[0].values).toEqual([0, 4]);
    expect(result.issues.some((i) => i.code === 'non-numeric-cells')).toBe(true);
  });

  it('caps series and categories and says so', () => {
    const rows = [['', ...Array.from({ length: 5 }, (_v, i) => `S${i}`)]];
    for (let r = 0; r < 6; r += 1) rows.push([`c${r}`, ...Array.from({ length: 5 }, () => '1')]);
    const { sheet, bounds } = sheetOf(rows);
    const result = extractChartSpec(sheet, bounds, options({ limits: { maxSeries: 2, maxCategories: 3 } }));
    expect(result.spec.series).toHaveLength(2);
    expect(result.spec.categories).toHaveLength(3);
    expect(result.issues).toContainEqual({ code: 'too-many-series', blocking: false, max: 2 });
    expect(result.issues).toContainEqual({ code: 'too-many-categories', blocking: false, max: 3 });
  });

  it('warns that circular charts use the first series only', () => {
    const { sheet, bounds } = sheetOf([
      ['', 'A', 'B'],
      ['x', '1', '2'],
    ]);
    expect(extractChartSpec(sheet, bounds, options({ kind: 'pie' })).issues).toContainEqual({ code: 'circular-first-series', blocking: false });
    expect(extractChartSpec(sheet, bounds, options({ kind: 'column' })).issues).toEqual([]);
  });

  it('keeps customised series colors', () => {
    const { sheet, bounds } = sheetOf([
      ['', 'A', 'B'],
      ['x', '1', '2'],
    ]);
    const result = extractChartSpec(sheet, bounds, options({ keepColors: ['#112233', undefined] }));
    expect(result.spec.series[0].color).toBe('#112233');
    // series without a kept color fall back to the palette when drawn
    expect(result.spec.series[1].color).toBeUndefined();
  });
});

describe('extractChartSpec rows orientation', () => {
  it('reads the same cells transposed', () => {
    const { sheet, bounds } = sheetOf([
      ['', 'Q1', 'Q2', 'Q3'],
      ['Sales', '10', '20', '30'],
      ['Cost', '1', '2', '3'],
    ]);
    const result = extractChartSpec(sheet, bounds, options({ orientation: 'rows' }));
    expect(result.spec.categories).toEqual(['Q1', 'Q2', 'Q3']);
    expect(result.spec.series.map((s) => s.name)).toEqual(['Sales', 'Cost']);
    expect(result.spec.series[0].values).toEqual([10, 20, 30]);
    expect(result.spec.series[1].values).toEqual([1, 2, 3]);
  });

  it('columns and rows give different series for the same cells', () => {
    const { sheet, bounds } = sheetOf([
      ['', 'A', 'B'],
      ['x', '1', '2'],
      ['y', '3', '4'],
    ]);
    const cols = extractChartSpec(sheet, bounds, options());
    const rows = extractChartSpec(sheet, bounds, options({ orientation: 'rows' }));
    expect(cols.spec.series).toHaveLength(2);
    expect(rows.spec.series).toHaveLength(2);
    expect(rows.spec.series.map((s) => s.name)).toEqual(['x', 'y']);
    expect(rows.spec.categories).toEqual(['A', 'B']);
  });
});

describe('workbookFromChartSpec', () => {
  const spec = sampleChartSpec('line', {
    ...labels,
    sampleSeries: (n) => `S${n}`,
    sampleCategory: (n) => `C${n}`,
  });

  it('round trips through extractChartSpec in both orientations', () => {
    for (const orientation of ['columns', 'rows'] as const) {
      const { workbook, bounds } = workbookFromChartSpec(spec, orientation, 'Chart');
      expect(bounds).toEqual(chartBoundsFor(spec, orientation));
      const result = extractChartSpec(workbook.sheets[0], bounds, options({ orientation, kind: 'line' }));
      expect(result.spec.categories).toEqual(spec.categories);
      expect(result.spec.series.map((s) => s.name)).toEqual(spec.series.map((s) => s.name));
      expect(result.spec.series.map((s) => s.values)).toEqual(spec.series.map((s) => s.values));
    }
  });

  it('writes numbers as numbers and labels as text', () => {
    const { workbook } = workbookFromChartSpec(spec, 'columns', 'Chart');
    expect(getCell(workbook.sheets[0], 1, 1)?.value).toBe(120);
    expect(getCell(workbook.sheets[0], 0, 1)?.value).toBe('S1');
    expect(getCell(workbook.sheets[0], 1, 0)?.value).toBe('C1');
  });

  it('keeps formulas editable afterwards', () => {
    const { workbook, bounds } = workbookFromChartSpec(spec, 'columns', 'Chart');
    workbook.sheets[0].cells[cellKey(1, 1)] = { raw: '=10*5', value: null };
    recalculateWorkbook(workbook);
    expect(extractChartSpec(workbook.sheets[0], bounds, options()).spec.series[0].values[0]).toBe(50);
  });
});

describe('limits', () => {
  it('sample chart has 4 categories and 2 series', () => {
    const sample = sampleChartSpec('column', { ...labels, sampleSeries: (n) => `S${n}`, sampleCategory: (n) => `C${n}` });
    expect(sample.categories).toHaveLength(4);
    expect(sample.series).toHaveLength(2);
  });

  it('resolveChartLimits grows to fit an existing chart but never beyond the hard caps', () => {
    const big = sampleChartSpec('column', { ...labels, sampleSeries: (n) => `S${n}`, sampleCategory: (n) => `C${n}` });
    expect(resolveChartLimits(undefined, big)).toEqual(DEFAULT_CHART_LIMITS);
    expect(resolveChartLimits({ maxCategories: 1, maxSeries: 1 }, big)).toEqual({ maxCategories: 4, maxSeries: 2 });
    const huge = resolveChartLimits({ maxCategories: 99999, maxSeries: 99999 }, undefined);
    expect(huge.maxCategories).toBeLessThan(99999);
    expect(huge.maxSeries).toBeLessThan(99999);
  });

  it('editor limits fit the current bounds so toggling orientation never prunes data', () => {
    const limits = { maxCategories: 10, maxSeries: 3 };
    expect(chartEditorLimits(limits, 'columns', { rows: 5, cols: 3 })).toEqual({ maxRows: 11, maxCols: 4 });
    expect(chartEditorLimits(limits, 'rows', { rows: 4, cols: 11 })).toEqual({ maxRows: 4, maxCols: 11 });
  });
});
