import { describe, expect, it } from 'vitest';
import { createChartElement } from '../presentation/model/slide-model';
import { getSlideTheme } from '../presentation/model/themes';
import {
  CHART_KINDS,
  chartKindToSheetChartType,
  chartKindToSlideChartType,
  chartSpecToJson,
  chartSpecTruncation,
  chartSpecToSheetChart,
  chartSpecToSlideFields,
  normalizeChartSpec,
  parseChartSpecJson,
  pickChartColor,
  sheetChartToSpec,
  sheetChartTypeToKind,
  slideChartToSpec,
  type ChartSpec,
} from './chart-spec';
import { CHART_PALETTE } from './chart-palette';

const sample: ChartSpec = {
  kind: 'column',
  title: 'Sales',
  categories: ['Q1', 'Q2', 'Q3'],
  series: [
    { name: 'A', values: [1, 2, 3], color: '#112233' },
    { name: 'B', values: [4, 5, 6] },
  ],
  legend: true,
};

describe('normalizeChartSpec', () => {
  it('keeps clean specs and pads/truncates series to the category count', () => {
    const n = normalizeChartSpec({ ...sample, series: [{ name: 'A', values: [1] }, { name: 'B', values: [1, 2, 3, 4, 5] }] });
    expect(n.categories).toEqual(['Q1', 'Q2', 'Q3', '4', '5']);
    expect(n.series[0].values).toEqual([1, 0, 0, 0, 0]);
    expect(n.series[1].values).toEqual([1, 2, 3, 4, 5]);
  });

  it('replaces NaN/Infinity/non-numbers and names empty labels', () => {
    const n = normalizeChartSpec({
      kind: 'line',
      categories: ['a', ''],
      series: [{ name: '', values: [Number.NaN, Number.POSITIVE_INFINITY] }],
    });
    expect(n.series[0].values).toEqual([0, 0]);
    expect(n.categories).toEqual(['a', '2']);
    expect(n.series[0].name).toBe('S1');
  });

  it('drops unsafe colors and unknown kinds, caps sizes', () => {
    const n = normalizeChartSpec({
      kind: 'wat' as never,
      categories: Array.from({ length: 500 }, (_v, i) => `c${i}`),
      series: Array.from({ length: 60 }, (_v, i) => ({ name: `s${i}`, values: [1], color: i === 0 ? 'url(#x)' : '"><script>' })),
    });
    expect(n.kind).toBe('column');
    expect(n.categories).toHaveLength(120);
    expect(n.series).toHaveLength(24);
    expect(n.series.every((s) => s.color === undefined)).toBe(true);
  });

  it('handles an empty spec', () => {
    const n = normalizeChartSpec({ kind: 'pie', categories: [], series: [] });
    expect(n).toMatchObject({ kind: 'pie', categories: [], series: [], legend: true });
  });
});

describe('pickChartColor', () => {
  it('accepts hex/rgb/keywords and falls back to the palette', () => {
    expect(pickChartColor('#abc', 0)).toBe('#abc');
    expect(pickChartColor('rgb(1, 2, 3)', 0)).toBe('rgb(1, 2, 3)');
    expect(pickChartColor('red', 0)).toBe('red');
    expect(pickChartColor('url(#x)', 1)).toBe(CHART_PALETTE[1]);
    expect(pickChartColor('#12345', 2, ['#111111', '#222222'])).toBe('#111111');
    expect(pickChartColor(undefined, -1)).toBe(CHART_PALETTE[CHART_PALETTE.length - 1]);
  });
});

describe('JSON carrier', () => {
  it('round-trips and rejects garbage', () => {
    const json = chartSpecToJson(sample);
    expect(parseChartSpecJson(json)).toEqual(normalizeChartSpec(sample));
    expect(parseChartSpecJson('{')).toBeNull();
    expect(parseChartSpecJson('null')).toBeNull();
    expect(parseChartSpecJson('{"kind":"column"}')).toBeNull();
    expect(parseChartSpecJson('{"kind":"x","categories":[],"series":[]}')).toBeNull();
  });

  it('sanitizes hostile content inside valid JSON', () => {
    const parsed = parseChartSpecJson(JSON.stringify({
      kind: 'bar',
      categories: ['<b>', 3],
      series: [{ name: 7, values: ['x', null, 5], color: 'javascript:alert(1)' }],
    }));
    expect(parsed).not.toBeNull();
    expect(parsed?.categories).toEqual(['<b>', '3', '3']);
    expect(parsed?.series[0].values).toEqual([0, 0, 5]);
    expect(parsed?.series[0].color).toBeUndefined();
  });
});

describe('slide adapter', () => {
  it('maps slide chart elements to the neutral spec and back without loss', () => {
    const theme = getSlideTheme('clean');
    for (const type of ['column', 'bar', 'line', 'area', 'pie', 'doughnut'] as const) {
      const el = createChartElement(type, theme, 'en');
      const spec = slideChartToSpec(el);
      expect(spec.kind).toBe(type);
      const back = chartSpecToSlideFields(spec);
      expect(back.exact).toBe(true);
      expect(back.chartType).toBe(type);
      expect(back.title).toBe(el.title);
      expect(back.categories).toEqual(el.categories);
      expect(back.series).toEqual(el.series);
      expect(back.showLegend).toBe(el.showLegend);
    }
  });

  it('maps every neutral kind exactly (area and doughnut included) and gives every series a color', () => {
    for (const kind of CHART_KINDS) expect(chartKindToSlideChartType(kind)).toEqual({ type: kind, exact: true });
    const fields = chartSpecToSlideFields({ ...sample, kind: 'area' });
    expect(fields.exact).toBe(true);
    expect(fields.chartType).toBe('area');
    expect(chartSpecToSlideFields({ ...sample, kind: 'doughnut' }).chartType).toBe('doughnut');
    expect(fields.series.map((s) => s.color)).toEqual(['#112233', CHART_PALETTE[1]]);
  });

  it('an unknown kind degrades to a column chart and says so', () => {
    expect(chartKindToSlideChartType('radar' as never)).toEqual({ type: 'column', exact: false });
  });
});

describe('sheet adapter', () => {
  it('has an identity mapping for all six kinds', () => {
    for (const kind of CHART_KINDS) {
      expect(sheetChartTypeToKind(chartKindToSheetChartType(kind))).toBe(kind);
    }
  });

  it('round-trips sheet data through the neutral spec', () => {
    const data = {
      categories: ['x', 'y'],
      series: [{ name: 'S', values: [3, 4], color: '#107C41' }],
    };
    const spec = sheetChartToSpec({ type: 'doughnut', title: 'T' }, data);
    expect(spec.kind).toBe('doughnut');
    const back = chartSpecToSheetChart(spec);
    expect(back).toEqual({ type: 'doughnut', title: 'T', data });
  });
});

describe('chartSpecTruncation (jr-05)', () => {
  it('is null within the caps and reports the kept counts beyond them', () => {
    const small = { kind: 'column' as const, categories: ['a', 'b'], series: [{ name: 's', values: [1, 2] }] };
    expect(chartSpecTruncation(small)).toBeNull();
    const categories = Array.from({ length: 200 }, (_v, i) => `c${i}`);
    const big = { kind: 'line' as const, categories, series: [{ name: 's', values: categories.map((_c, i) => i) }] };
    expect(chartSpecTruncation(big)).toEqual({ categories: 120 });
    expect(normalizeChartSpec(big).categories).toHaveLength(120);
  });
});
