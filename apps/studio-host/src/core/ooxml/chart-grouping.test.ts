import { describe, expect, it } from 'vitest';
import { childElements, findDescendants, parseXml } from '../docx/xml';
import { validateChartOrder } from '../../test-support/ooxml-order';
import { parseChartSpaceXml } from './chart-read';
import { CHART_PART_KINDS, type ChartPartKind, type ChartPartModel } from './chart-types';
import { buildChartSpaceXml } from './chart-write';

const BASE: ChartPartModel = {
  kind: 'column',
  title: '분기 실적',
  showLegend: true,
  categories: { labels: ['1분기', '2분기', '3분기'] },
  series: [
    { name: '목표', color: '#2563EB', values: [10, 20, 30] },
    { name: '실적', color: '#D24726', values: [12, 18, 33] },
  ],
};

function model(kind: ChartPartKind, patch: Partial<ChartPartModel>): ChartPartModel {
  return { ...BASE, ...patch, kind };
}

describe('DrawingML chart: grouping, bar spacing and approximations (pptx-03 / pptx-04)', () => {
  const GROUPED: ChartPartKind[] = ['column', 'bar', 'line', 'area'];

  for (const kind of GROUPED) {
    for (const grouping of ['stacked', 'percentStacked'] as const) {
      it(`${kind} / ${grouping} is written, schema-ordered and read back`, () => {
        const xml = buildChartSpaceXml(model(kind, { grouping }));
        expect(validateChartOrder(xml)).toEqual([]);
        const group = findDescendants(parseXml(xml), kind === 'line' ? 'lineChart' : kind === 'area' ? 'areaChart' : 'barChart')[0];
        expect(childElements(group, 'grouping')[0].attrs.val).toBe(grouping);
        expect(parseChartSpaceXml(xml).grouping).toBe(grouping);
      });
    }
  }

  it('stacked bars carry overlap 100 (Office draws them side by side otherwise) and clustered bars carry none', () => {
    const stacked = parseXml(buildChartSpaceXml(model('column', { grouping: 'stacked' })));
    expect(findDescendants(stacked, 'overlap')[0].attrs.val).toBe('100');
    expect(findDescendants(parseXml(buildChartSpaceXml(model('column', {}))), 'overlap')).toHaveLength(0);
  });

  it('keeps a non-default gapWidth and overlap, and drops the defaults so a re-save writes the same part', () => {
    const custom = buildChartSpaceXml(model('column', { gapWidth: 40, overlap: -20 }));
    const parsed = parseChartSpaceXml(custom);
    expect(parsed.gapWidth).toBe(40);
    expect(parsed.overlap).toBe(-20);
    const plain = parseChartSpaceXml(buildChartSpaceXml(model('column', {})));
    expect(plain.gapWidth).toBeUndefined();
    expect(plain.overlap).toBeUndefined();
    const stackedDefault = parseChartSpaceXml(buildChartSpaceXml(model('column', { grouping: 'stacked' })));
    expect(stackedDefault.overlap).toBeUndefined();
    expect(stackedDefault.grouping).toBe('stacked');
  });

  it('is idempotent: read -> write -> read gives the same grouping, gap and overlap', () => {
    const first = buildChartSpaceXml(model('bar', { grouping: 'percentStacked', gapWidth: 80, overlap: 60 }));
    const parsed = parseChartSpaceXml(first);
    const second = buildChartSpaceXml(
      model('bar', { grouping: parsed.grouping, gapWidth: parsed.gapWidth, overlap: parsed.overlap }),
    );
    const again = parseChartSpaceXml(second);
    expect([again.grouping, again.gapWidth, again.overlap]).toEqual(['percentStacked', 80, 60]);
  });

  it('clamps out-of-range spacing values and ignores garbage', () => {
    const wrap = (inner: string) =>
      `<c:chartSpace xmlns:c="x"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="bogus"/>${inner}</c:barChart></c:plotArea></c:chart></c:chartSpace>`;
    const parsed = parseChartSpaceXml(wrap('<c:gapWidth val="9999"/><c:overlap val="-500"/>'));
    expect(parsed.gapWidth).toBe(500);
    expect(parsed.overlap).toBe(-100);
    expect(parsed.grouping).toBeUndefined();
    const garbage = parseChartSpaceXml(wrap('<c:gapWidth val="wide"/><c:overlap val=""/>'));
    expect(garbage.gapWidth).toBeUndefined();
    expect(garbage.overlap).toBeUndefined();
  });

  it('writes 0% axis labels for percent-stacked charts only', () => {
    expect(buildChartSpaceXml(model('column', { grouping: 'percentStacked' }))).toContain('formatCode="0%"');
    expect(buildChartSpaceXml(model('column', { grouping: 'stacked' }))).not.toContain('formatCode="0%"');
  });

  it('reports closest kinds for radar / scatter / bubble / stock / surface groups with their data', () => {
    const ser = (cat: 'cat' | 'xVal', val: 'val' | 'yVal') =>
      `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>S</c:v></c:tx>` +
      `<c:${cat}><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numLit></c:${cat}>` +
      `<c:${val}><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>5</c:v></c:pt><c:pt idx="1"><c:v>6</c:v></c:pt></c:numLit></c:${val}></c:ser>`;
    const wrap = (group: string, body: string) => `<c:chartSpace xmlns:c="x"><c:chart><c:plotArea><c:${group}>${body}</c:${group}></c:plotArea></c:chart></c:chartSpace>`;
    const expected: Array<[string, string, ChartPartKind]> = [
      ['radarChart', ser('cat', 'val'), 'line'],
      ['scatterChart', ser('xVal', 'yVal'), 'line'],
      ['stockChart', ser('cat', 'val'), 'line'],
      ['bubbleChart', ser('xVal', 'yVal'), 'column'],
      ['surfaceChart', ser('cat', 'val'), 'column'],
      ['surface3DChart', ser('cat', 'val'), 'column'],
    ];
    for (const [group, body, kind] of expected) {
      const parsed = parseChartSpaceXml(wrap(group, body));
      expect(parsed.kind, group).toBeNull();
      expect(parsed.approximation?.reason, group).toBe('unsupported-kind');
      expect(parsed.approximation?.kind, group).toBe(kind);
      expect(parsed.approximation?.groups, group).toEqual([group]);
      expect(parsed.approximation?.series[0].values, group).toEqual([5, 6]);
      expect(parsed.approximation?.series[0].categories, group).toEqual(['1', '2']);
    }
  });

  it('a combo chart keeps the first supported group as the kind and lists every series in the approximation', () => {
    const lit = (v: number) => `<c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>${v}</c:v></c:pt></c:numLit></c:val>`;
    const xml =
      '<c:chartSpace xmlns:c="x"><c:chart><c:plotArea>' +
      `<c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/>${lit(1)}</c:ser></c:barChart>` +
      `<c:lineChart><c:ser><c:idx val="1"/><c:order val="1"/>${lit(2)}</c:ser></c:lineChart>` +
      '</c:plotArea></c:chart></c:chartSpace>';
    const parsed = parseChartSpaceXml(xml);
    expect(parsed.kind).toBe('column');
    expect(parsed.series).toHaveLength(1);
    expect(parsed.approximation?.reason).toBe('combo');
    expect(parsed.approximation?.series.map((s) => s.values)).toEqual([[1], [2]]);
    expect(parsed.approximation?.groups).toEqual(['barChart', 'lineChart']);
  });

  it('a plain single-group chart has no approximation', () => {
    for (const kind of CHART_PART_KINDS) expect(parseChartSpaceXml(buildChartSpaceXml(model(kind, {}))).approximation, kind).toBeUndefined();
  });
});
