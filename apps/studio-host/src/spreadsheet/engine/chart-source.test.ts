import { describe, expect, it } from 'vitest';
import { formatQualifiedRef, parseQualifiedRef, quoteSheetName, refKey } from './chart-refs';
import { deriveChartLayout } from './chart-layout';
import { CHART_SOURCE_COLORS, resolveChartSource } from './chart-source';
import { recalculateWorkbook } from './calc-engine';
import { parseRangeRef } from './cell-ref';
import { createSampleWorkbook } from './sample-workbooks';
import { createEmptySheet, createWorkbook, type CellStyle, type ChartSpec, type Worksheet } from './workbook-model';

type Row = Array<string | number | null>;

function sheetOf(name: string, rows: Row[], styles: Record<string, CellStyle> = {}): Worksheet {
  const sheet = createEmptySheet(name, `id-${name}`);
  rows.forEach((row, r) => {
    row.forEach((v, c) => {
      if (v === null) return;
      const style = styles[`${r}:${c}`];
      sheet.cells[`${r}:${c}`] = { raw: String(v), value: v, ...(style ? { style } : {}) };
    });
  });
  return sheet;
}

function layoutOf(rows: Row[], range: string) {
  const sheet = sheetOf('S', rows);
  return deriveChartLayout(sheet, parseRangeRef(range)!);
}

const SPEC: ChartSpec = { id: 'c', type: 'column', title: 't', dataRange: 'A1:C4', x: 0, y: 0, width: 300, height: 200 };

describe('chart formula references', () => {
  it('quotes sheet names only when Excel requires it', () => {
    expect(quoteSheetName('Sheet1')).toBe('Sheet1');
    expect(quoteSheetName('매출')).toBe('매출');
    expect(quoteSheetName('My Sheet')).toBe("'My Sheet'");
    expect(quoteSheetName("it's")).toBe("'it''s'");
    expect(quoteSheetName('2024')).toBe("'2024'");
    expect(quoteSheetName('A1')).toBe("'A1'");
    expect(quoteSheetName('R1C1')).toBe("'R1C1'");
    expect(quoteSheetName('TRUE')).toBe("'TRUE'");
    expect(quoteSheetName('a-b')).toBe("'a-b'");
    expect(quoteSheetName('시트 1')).toBe("'시트 1'");
  });

  it('formats absolute references and parses them back', () => {
    const range = parseRangeRef('B2:B6')!;
    expect(formatQualifiedRef('Sheet 1', range)).toBe("'Sheet 1'!$B$2:$B$6");
    expect(formatQualifiedRef('Data', parseRangeRef('B1')!)).toBe('Data!$B$1');
    for (const [text, sheetName, key] of [
      ["'Sheet 1'!$B$2:$B$6", 'Sheet 1', 'sheet 1|1:1:5:1'],
      ['Data!$B$1', 'Data', 'data|0:1:0:1'],
      ["'it''s'!A1:C3", "it's", "it's|0:0:2:2"],
      ['매출!$A$2:$A$5', '매출', '매출|1:0:4:0'],
    ] as const) {
      const parsed = parseQualifiedRef(text);
      expect(parsed?.sheetName).toBe(sheetName);
      expect(refKey(parsed)).toBe(key);
    }
  });

  it('rejects references the sheet model cannot address', () => {
    for (const text of ['Sheet1!$A:$A', 'Sheet1!$1:$1', '(Sheet1!$A$1,Sheet1!$A$3)', 'Sheet1:Sheet3!A1', '$A$1:$A$5', 'Sheet1!MyName', '']) {
      expect(parseQualifiedRef(text), text).toBeNull();
    }
  });
});

describe('chart source layout', () => {
  it('detects header row, category column and series columns on the sales sample', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    const layout = deriveChartLayout(wb.sheets[0], parseRangeRef(wb.sheets[0].charts[0].dataRange)!);
    expect(layout).toEqual({ headerRow: 1, catCol: 0, seriesCols: [1, 2, 3, 4], firstRow: 2, lastRow: 5 });
  });

  it('treats a year run in the first column as categories', () => {
    const layout = layoutOf([['', 'Sales'], [2021, 5], [2022, 7], [2023, 9]], 'A1:B4');
    expect(layout.catCol).toBe(0);
    expect(layout.seriesCols).toEqual([1]);
    const noHeader = layoutOf([[2021, 5], [2022, 7], [2023, 9]], 'A1:B3');
    expect(noHeader).toMatchObject({ headerRow: null, catCol: 0, seriesCols: [1] });
  });

  it('keeps a non-year numeric first column as a series (categories are 1..n)', () => {
    const layout = layoutOf([['Price', 'Qty'], [10, 3], [20, 5], [35, 8]], 'A1:B4');
    expect(layout).toMatchObject({ headerRow: 0, catCol: null, seriesCols: [0, 1] });
  });

  it('uses a blank header corner as the category marker and skips text-only columns', () => {
    const layout = layoutOf([['', 'A', 'Note'], [1, 4, 'x'], [2, 5, 'y']], 'A1:C3');
    expect(layout).toMatchObject({ headerRow: 0, catCol: 0, seriesCols: [1] });
  });

  it('handles single-column and header-less ranges', () => {
    expect(layoutOf([['Total'], [3], [4], [5]], 'A1:A4')).toMatchObject({ headerRow: 0, catCol: null, seriesCols: [0], firstRow: 1 });
    expect(layoutOf([[3], [4], [5]], 'A1:A3')).toMatchObject({ headerRow: null, catCol: null, seriesCols: [0], firstRow: 0 });
    expect(layoutOf([['a', 1], ['b', 2]], 'A1:B2')).toMatchObject({ headerRow: null, catCol: 0, seriesCols: [1], firstRow: 0 });
  });
});

describe('resolveChartSource', () => {
  it('resolves names, categories, values and cell formulas from the sales sample', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    const resolved = resolveChartSource(wb, 0, wb.sheets[0].charts[0]);
    expect(resolved.series).toHaveLength(4);
    expect(resolved.series[0].name).toBe('1분기');
    expect(resolved.series[0].nameRef).toEqual({ sheetIndex: 0, range: parseRangeRef('B2')! });
    expect(resolved.series[0].valueRef).toEqual({ sheetIndex: 0, range: parseRangeRef('B3:B6')! });
    expect(resolved.series[0].values).toEqual([1840000, 1260000, 980000, 640000]);
    expect(resolved.series[0].formatCode).toContain('₩');
    expect(resolved.categories?.labels).toEqual(['알파 프로', '클라우드 팩', '스튜디오 에디션', '모바일 확장']);
    expect(resolved.categories?.ref).toEqual({ sheetIndex: 0, range: parseRangeRef('A3:A6')! });
    expect(resolved.categories?.numbers).toBeUndefined();
  });

  it('formats category text (dates, currency) and keeps numeric categories numeric', () => {
    const sheet = sheetOf('S', [['', 'v'], [2021, 1], [2022, 2]], { '1:0': { numFmt: '0' } });
    const wb = createWorkbook('t.xlsx', [sheet]);
    const resolved = resolveChartSource(wb, 0, { ...SPEC, dataRange: 'A1:B3' });
    expect(resolved.categories?.labels).toEqual(['2021', '2022']);
    expect(resolved.categories?.numbers).toEqual([2021, 2022]);
    expect(resolved.categories?.formatCode).toBe('0');
  });

  it('turns text, boolean and error cells into blank points', () => {
    const sheet = sheetOf('S', [['', 'v'], ['a', 1], ['b', 'x'], ['c', 3]]);
    sheet.cells['3:1'] = { raw: '=1/0', value: { error: '#DIV/0!' } };
    const wb = createWorkbook('t.xlsx', [sheet]);
    expect(resolveChartSource(wb, 0, { ...SPEC, dataRange: 'A1:B4' }).series[0].values).toEqual([1, null, null]);
  });

  it('applies colour overrides and falls back to the sheet palette', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    const spec = { ...wb.sheets[0].charts[0], colors: ['#112233'] };
    const colors = resolveChartSource(wb, 0, spec).series.map((s) => s.color);
    expect(colors[0]).toBe('#112233');
    expect(colors[1]).toBe(CHART_SOURCE_COLORS[1]);
  });

  it('returns an empty chart for an invalid range', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    expect(resolveChartSource(wb, 0, { ...SPEC, dataRange: 'not a range' })).toEqual({ categories: null, series: [] });
  });

  it('resolves explicit series against other sheets and falls back to cached values for missing sheets', () => {
    const data = sheetOf('Data', [['m', 'Sales'], ['Jan', 10], ['Feb', 20]]);
    const host = createEmptySheet('Charts', 'host');
    const wb = createWorkbook('t.xlsx', [host, data]);
    recalculateWorkbook(wb);
    const spec: ChartSpec = {
      ...SPEC,
      dataRange: '',
      series: [
        { name: 'cached', nameRef: 'Data!$B$1', catRef: 'Data!$A$2:$A$3', valRef: 'Data!$B$2:$B$3', values: [0, 0] },
        { name: 'Gone', nameRef: 'Missing!$B$1', catRef: 'Missing!$A$2:$A$3', valRef: 'Missing!$B$2:$B$3', values: [7, 8], color: '#ABCDEF' },
      ],
    };
    const resolved = resolveChartSource(wb, 0, spec);
    expect(resolved.series[0]).toMatchObject({ name: 'Sales', values: [10, 20], valueRef: { sheetIndex: 1 } });
    expect(resolved.series[1]).toMatchObject({ name: 'Gone', values: [7, 8], color: '#ABCDEF' });
    expect(resolved.series[1].valueRef).toBeUndefined();
    expect(resolved.categories?.labels).toEqual(['Jan', 'Feb']);
    expect(resolved.categories?.ref).toBeDefined();
  });
});
