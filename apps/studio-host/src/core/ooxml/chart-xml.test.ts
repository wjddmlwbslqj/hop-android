import { describe, expect, it } from 'vitest';
import { childElements, findDescendants, parseXml } from '../docx/xml';
import { validateChartOrder } from '../../test-support/ooxml-order';
import { parseChartSpaceXml } from './chart-read';
import { CHART_PART_KINDS, type ChartPartKind, type ChartPartModel } from './chart-types';
import { buildChartSpaceXml } from './chart-write';
import { stripInvalidXmlChars, xmlText } from './chart-xml-primitives';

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

const CONFIGS: Array<{ label: string; patch: Partial<ChartPartModel> }> = [
  { label: 'default', patch: {} },
  { label: 'negative values', patch: { series: [{ name: 'Δ', color: '#059669', values: [-5, 0, 7.5] }] } },
  { label: 'korean text', patch: { title: '한글 제목\n둘째 줄', categories: { labels: ['가', '나다', '라마바'] } } },
  { label: 'xml special characters', patch: { title: `A&B <C> "D" 'E'`, categories: { labels: ['<x>', 'a&b', '"q"'] }, series: [{ name: '</c:v>&amp;', color: '#000000', values: [1, 2, 3] }] } },
  { label: 'empty series list', patch: { series: [] } },
  { label: 'no categories', patch: { categories: null } },
  { label: 'blank points', patch: { series: [{ name: 'gap', color: '#D97706', values: [1, null, 3] }] } },
  { label: 'numeric categories', patch: { categories: { labels: ['2022', '2023', '2024'], numbers: [2022, 2023, 2024] } } },
  { label: 'no title, no legend', patch: { title: '', showLegend: false } },
  { label: 'single point', patch: { categories: { labels: ['only'] }, series: [{ name: 's', color: '#7C3AED', values: [42] }] } },
  { label: 'many series (palette wrap)', patch: { series: Array.from({ length: 8 }, (_v, i) => ({ name: `S${i}`, color: '', values: [i, i + 1, i + 2] })) } },
  { label: 'invalid colour falls back', patch: { series: [{ name: 'c', color: 'not-a-colour', values: [1, 2, 3] }] } },
];

function model(kind: ChartPartKind, patch: Partial<ChartPartModel>): ChartPartModel {
  return { ...BASE, ...patch, kind };
}

describe('DrawingML chart writer: CT_* sequence order', () => {
  for (const kind of CHART_PART_KINDS) {
    for (const { label, patch } of CONFIGS) {
      it(`${kind} / ${label} is schema-ordered, well-formed and self-contained`, () => {
        const xml = buildChartSpaceXml(model(kind, patch));
        expect(validateChartOrder(xml)).toEqual([]);
        expect(xml).not.toContain('externalData');
      });
    }
  }

  it('orders c:ser children per chart type (spPr before invertIfNegative; no invertIfNegative in pie; smooth last in line)', () => {
    const order = (kind: ChartPartKind) => {
      const root = parseXml(buildChartSpaceXml(model(kind, {})));
      const ser = findDescendants(root, 'ser')[0];
      return childElements(ser).map((c) => c.local);
    };
    expect(order('column')).toEqual(['idx', 'order', 'tx', 'spPr', 'invertIfNegative', 'cat', 'val']);
    expect(order('bar')).toEqual(['idx', 'order', 'tx', 'spPr', 'invertIfNegative', 'cat', 'val']);
    expect(order('line')).toEqual(['idx', 'order', 'tx', 'spPr', 'marker', 'cat', 'val', 'smooth']);
    expect(order('area')).toEqual(['idx', 'order', 'tx', 'spPr', 'cat', 'val']);
    expect(order('pie')).toEqual(['idx', 'order', 'tx', 'dPt', 'dPt', 'dPt', 'cat', 'val']);
    expect(order('doughnut')).toEqual(['idx', 'order', 'tx', 'dPt', 'dPt', 'dPt', 'cat', 'val']);
  });

  it('orders axes children and adds crossBetween to the value axis', () => {
    const root = parseXml(buildChartSpaceXml(model('column', {})));
    const cat = findDescendants(root, 'catAx')[0];
    const val = findDescendants(root, 'valAx')[0];
    expect(childElements(cat).map((c) => c.local)).toEqual([
      'axId', 'scaling', 'delete', 'axPos', 'numFmt', 'majorTickMark', 'minorTickMark', 'tickLblPos', 'crossAx', 'crosses', 'auto', 'lblAlgn', 'lblOffset', 'noMultiLvlLbl',
    ]);
    expect(childElements(val).map((c) => c.local)).toEqual([
      'axId', 'scaling', 'delete', 'axPos', 'majorGridlines', 'numFmt', 'majorTickMark', 'minorTickMark', 'tickLblPos', 'crossAx', 'crosses', 'crossBetween',
    ]);
  });

  it('orders c:chart and c:chartSpace children, including the legend', () => {
    const root = parseXml(buildChartSpaceXml(model('line', {})));
    expect(childElements(root).map((c) => c.local)).toEqual(['date1904', 'lang', 'roundedCorners', 'chart', 'spPr', 'txPr']);
    const chart = childElements(root, 'chart')[0];
    expect(childElements(chart).map((c) => c.local)).toEqual(['title', 'autoTitleDeleted', 'plotArea', 'legend', 'plotVisOnly', 'dispBlanksAs']);
    const plot = childElements(chart, 'plotArea')[0];
    expect(childElements(plot).map((c) => c.local)).toEqual(['layout', 'lineChart', 'catAx', 'valAx']);
  });

  it('pie and doughnut have no axes; pie keeps only the first series', () => {
    const pie = parseXml(buildChartSpaceXml(model('pie', {})));
    expect(findDescendants(pie, 'catAx')).toHaveLength(0);
    expect(findDescendants(pie, 'ser')).toHaveLength(1);
    const ring = parseXml(buildChartSpaceXml(model('doughnut', {})));
    expect(findDescendants(ring, 'ser')).toHaveLength(2);
    expect(childElements(findDescendants(ring, 'doughnutChart')[0]).map((c) => c.local)).toEqual(['varyColors', 'ser', 'ser', 'firstSliceAng', 'holeSize']);
  });

  it('horizontal bars reverse the category axis and cross the value axis at the max category', () => {
    const root = parseXml(buildChartSpaceXml(model('bar', {})));
    expect(findDescendants(root, 'barDir')[0].attrs.val).toBe('bar');
    expect(findDescendants(findDescendants(root, 'catAx')[0], 'orientation')[0].attrs.val).toBe('maxMin');
    expect(findDescendants(findDescendants(root, 'valAx')[0], 'crosses')[0].attrs.val).toBe('max');
  });

  it('puts category labels at the low edge when a series has negative values', () => {
    const neg = parseXml(buildChartSpaceXml(model('column', { series: [{ name: 'n', color: '#000000', values: [-1, 2, 3] }] })));
    expect(findDescendants(findDescendants(neg, 'catAx')[0], 'tickLblPos')[0].attrs.val).toBe('low');
    const pos = parseXml(buildChartSpaceXml(model('column', {})));
    expect(findDescendants(findDescendants(pos, 'catAx')[0], 'tickLblPos')[0].attrs.val).toBe('nextTo');
  });

  it('writes literals when no refs are given and refs + caches when they are', () => {
    const literal = buildChartSpaceXml(model('column', {}));
    expect(literal).toContain('<c:strLit>');
    expect(literal).toContain('<c:numLit>');
    expect(literal).not.toContain('<c:f>');

    const linked = buildChartSpaceXml(
      model('column', {
        categories: { labels: ['a', 'b', 'c'], ref: "'시트 1'!$A$2:$A$4" },
        series: [{ name: 'S', nameRef: "'시트 1'!$B$1", color: '#2563EB', values: [1, 2, 3], valueRef: "'시트 1'!$B$2:$B$4" }],
      }),
    );
    expect(linked).toContain('<c:numRef>');
    expect(linked).toContain('<c:strRef>');
    expect(linked).toContain('<c:numCache>');
    expect(linked).toContain('<c:strCache>');
    expect(linked).toContain('<c:f>&apos;시트 1&apos;!$A$2:$A$4</c:f>');
    expect(validateChartOrder(linked)).toEqual([]);
  });

  it('omits blank points from the cache and keeps ptCount', () => {
    const xml = buildChartSpaceXml(model('line', { series: [{ name: 'g', color: '#2563EB', values: [1, null, 3] }] }));
    const val = findDescendants(parseXml(xml), 'val')[0];
    const lit = childElements(val, 'numLit')[0];
    expect(childElements(lit, 'ptCount')[0].attrs.val).toBe('3');
    expect(childElements(lit, 'pt').map((pt) => pt.attrs.idx)).toEqual(['0', '2']);
  });

  it('numeric categories become numLit and omit nothing', () => {
    const xml = buildChartSpaceXml(model('column', { categories: { labels: ['2022', '2023'], numbers: [2022, 2023] } }));
    const cat = findDescendants(parseXml(xml), 'cat')[0];
    expect(childElements(cat).map((c) => c.local)).toEqual(['numLit']);
  });
});

describe('schema-order validator (test-support)', () => {
  const wrap = (ser: string, group = 'barChart') =>
    `<c:chartSpace xmlns:c="x"><c:chart><c:plotArea><c:layout/><c:${group}><c:barDir val="col"/>${ser}<c:axId val="1"/><c:axId val="2"/></c:${group}></c:plotArea></c:chart></c:chartSpace>`;

  it('flags the legacy bug: invertIfNegative before spPr in a bar series', () => {
    const legacy = wrap('<c:ser><c:idx val="0"/><c:order val="0"/><c:invertIfNegative val="0"/><c:spPr/><c:cat><c:strLit/></c:cat><c:val><c:numLit/></c:val></c:ser>');
    expect(validateChartOrder(legacy).join('\n')).toContain('<spPr> is out of order');
  });

  it('flags invertIfNegative inside a pie series and a missing axId', () => {
    const pie = '<c:chartSpace xmlns:c="x"><c:chart><c:plotArea><c:pieChart><c:ser><c:idx val="0"/><c:order val="0"/><c:invertIfNegative val="0"/></c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>';
    expect(validateChartOrder(pie).join('\n')).toContain('<invertIfNegative> is not allowed here');
    expect(validateChartOrder(wrap('<c:ser><c:idx val="0"/><c:order val="0"/></c:ser>').replace('<c:axId val="1"/><c:axId val="2"/>', '')).join('\n')).toContain('missing required <axId>');
  });

  it('flags an empty or double-source c:cat and an externalData reference', () => {
    const doubled = wrap('<c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strLit/><c:numLit/></c:cat></c:ser>');
    expect(validateChartOrder(doubled).join('\n')).toContain('expected exactly one of');
    expect(validateChartOrder('<c:chartSpace xmlns:c="x"><c:chart><c:plotArea/></c:chart><c:externalData/></c:chartSpace>').join('\n')).toContain('externalData');
  });
});

describe('DrawingML chart writer: text safety', () => {
  it('escapes markup characters and survives a parse round trip', () => {
    const title = `A&B <C> "D" 'E'`;
    const xml = buildChartSpaceXml(model('column', { title, categories: { labels: ['<x>', 'a&b'] }, series: [{ name: '</c:v>', color: '#000000', values: [1, 2] }] }));
    expect(xml).not.toContain('<C>');
    expect(xml).not.toContain('<x>');
    const parsed = parseChartSpaceXml(xml);
    expect(parsed.title).toBe(title);
    expect(parsed.series[0].categories).toEqual(['<x>', 'a&b']);
    expect(parsed.series[0].name).toBe('</c:v>');
  });

  it('strips characters that are illegal in XML 1.0 (controls, lone surrogates, U+FFFE/U+FFFF)', () => {
    expect(stripInvalidXmlChars('a\uD800b\uDC00c￾d￿e😀')).toBe('abcde😀');
    expect(xmlText('x\u0000y\u0008z')).toBe('xyz');
    const xml = buildChartSpaceXml(model('column', { title: 'T\u0000\uD800itle', categories: { labels: ['c￿'] } }));
    expect(parseChartSpaceXml(xml).title).toBe('Title');
    // Well-formedness: every character of the output is a legal XML 1.0 char.
    expect(/[\u0000-\u0008\u000b\u000c\u000e-\u001f￾￿]/.test(xml)).toBe(false);
  });

  it('writes non-finite numbers as blank points (never NaN/Infinity)', () => {
    const xml = buildChartSpaceXml(model('column', { series: [{ name: 'n', color: '#2563EB', values: [1, Number.NaN, Number.POSITIVE_INFINITY] }] }));
    expect(xml).not.toMatch(/NaN|Infinity/);
  });
});

describe('DrawingML chart reader', () => {
  it('round-trips kind, title, legend, series names/colours/values and categories', () => {
    for (const kind of CHART_PART_KINDS) {
      const parsed = parseChartSpaceXml(buildChartSpaceXml(model(kind, {})));
      expect(parsed.kind).toBe(kind);
      expect(parsed.title).toBe('분기 실적');
      expect(parsed.hasLegend).toBe(true);
      const expectedSeries = kind === 'pie' ? 1 : 2;
      expect(parsed.series).toHaveLength(expectedSeries);
      expect(parsed.series[0].categories).toEqual(['1분기', '2분기', '3분기']);
      expect(parsed.series[0].values).toEqual([10, 20, 30]);
      expect(parsed.series[0].name).toBe('목표');
      if (kind !== 'pie' && kind !== 'doughnut') expect(parsed.series[0].color).toBe('#2563EB');
    }
  });

  it('reads sparse points by idx (Office omits blank cells from caches)', () => {
    const xml =
      '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:lineChart><c:ser>' +
      '<c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>S!$B$2:$B$6</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="5"/>' +
      '<c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="3"><c:v>4.5</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>';
    const parsed = parseChartSpaceXml(xml);
    expect(parsed.kind).toBe('line');
    expect(parsed.series[0].values).toEqual([1, null, null, 4.5, null]);
    expect(parsed.series[0].valRef).toBe('S!$B$2:$B$6');
  });

  it('maps 3-D and bar-direction variants and flags unsupported groups', () => {
    const wrap = (inner: string) => `<c:chartSpace xmlns:c="x"><c:chart><c:plotArea>${inner}</c:plotArea></c:chart></c:chartSpace>`;
    expect(parseChartSpaceXml(wrap('<c:bar3DChart><c:barDir val="bar"/></c:bar3DChart>')).kind).toBe('bar');
    expect(parseChartSpaceXml(wrap('<c:bar3DChart><c:barDir val="col"/></c:bar3DChart>')).kind).toBe('column');
    expect(parseChartSpaceXml(wrap('<c:area3DChart/>')).kind).toBe('area');
    expect(parseChartSpaceXml(wrap('<c:pie3DChart/>')).kind).toBe('pie');
    expect(parseChartSpaceXml(wrap('<c:scatterChart><c:ser/></c:scatterChart>')).kind).toBeNull();
    expect(parseChartSpaceXml(wrap('<c:radarChart/>')).series).toEqual([]);
  });

  it('tolerates charts without a plot area or series', () => {
    expect(parseChartSpaceXml('<c:chartSpace xmlns:c="x"/>')).toEqual({ kind: null, title: '', hasLegend: false, series: [] });
  });
});
