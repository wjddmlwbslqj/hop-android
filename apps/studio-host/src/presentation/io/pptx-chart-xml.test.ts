import { describe, expect, it } from 'vitest';
import { childElements, findDescendants, parseXml } from '../../core/docx/xml';
import { readZipEntries } from '../../core/docx/zip';
import { validateChartOrder } from '../../test-support/ooxml-order';
import { createSampleDeck, type SampleDeckId } from '../model/sample-decks';
import { createChartElement, type ChartElement, type SlideChartType } from '../model/slide-model';
import { getSlideTheme } from '../model/themes';
import { buildChartXml, parseChartXml } from './pptx-chart-xml';
import { readPptxBytes } from './pptx-read';
import { writePptxBytes } from './pptx-write';

const decoder = new TextDecoder('utf-8');

/** `parseChartXml` of a part that must be readable. */
function parse(xml: string): NonNullable<ReturnType<typeof parseChartXml>> {
  const parsed = parseChartXml(xml);
  if (!parsed) throw new Error('chart part was not readable');
  return parsed;
}
const THEME = getSlideTheme('clean');
const TYPES: SlideChartType[] = ['column', 'bar', 'line', 'area', 'pie', 'doughnut'];

function chart(type: SlideChartType, patch: Partial<ChartElement> = {}): ChartElement {
  return createChartElement(type, THEME, 'ko', {
    title: '분기 실적',
    categories: ['1분기', '2분기', '3분기'],
    series: [
      { name: '목표', color: '#2563EB', values: [10, 20, 30] },
      { name: '실적', color: '#D24726', values: [12, 18, 33] },
    ],
    ...patch,
  });
}

const VARIANTS: Array<{ label: string; patch: Partial<ChartElement> }> = [
  { label: 'plain', patch: {} },
  { label: 'negative values', patch: { series: [{ name: '증감', color: '#059669', values: [-5, 0, 7.5] }, { name: 'B', color: '#D97706', values: [-1e3, 2e3, -3] }] } },
  { label: 'multiple series', patch: { series: Array.from({ length: 5 }, (_v, i) => ({ name: `S${i + 1}`, color: '#2563EB', values: [i, i * 2, i * 3] })) } },
  { label: 'Korean text', patch: { title: '한글 제목', categories: ['가나다', '라마바', '사아자'] } },
  { label: 'characters needing escape', patch: { title: `A&B <C> "D" 'E'`, categories: ['<x>', 'a&b', ']]>'], series: [{ name: '</c:v>&', color: '#000000', values: [1, 2, 3] }] } },
  { label: 'empty series', patch: { series: [] } },
  { label: 'empty categories', patch: { categories: [] } },
  { label: 'ragged values and non-finite numbers', patch: { series: [{ name: 'r', color: '#2563EB', values: [1, Number.NaN] }, { name: 'long', color: '#D24726', values: [1, 2, 3, 4, 5] }] } },
  { label: 'no title / no legend', patch: { title: '', showLegend: false } },
  { label: 'missing colour', patch: { series: [{ name: 'c', color: '', values: [1, 2, 3] }] } },
];

describe('PPTX chart part (c:chartSpace)', () => {
  for (const type of TYPES) {
    for (const { label, patch } of VARIANTS) {
      it(`${type} / ${label}: schema-ordered, self-contained`, () => {
        const xml = buildChartXml(chart(type, patch));
        expect(validateChartOrder(xml)).toEqual([]);
        expect(xml).not.toContain('<c:f>');
        expect(xml).not.toContain('numRef');
        expect(xml).toContain('numLit');
        expect(xml).toContain('strLit');
      });
    }
  }

  it('fixes the legacy ser order: spPr before invertIfNegative, none in pie, smooth in line', () => {
    const serChildren = (type: SlideChartType) =>
      childElements(findDescendants(parseXml(buildChartXml(chart(type))), 'ser')[0]).map((c) => c.local);
    expect(serChildren('column')).toEqual(['idx', 'order', 'tx', 'spPr', 'invertIfNegative', 'cat', 'val']);
    expect(serChildren('bar')).toEqual(['idx', 'order', 'tx', 'spPr', 'invertIfNegative', 'cat', 'val']);
    expect(serChildren('line')).toEqual(['idx', 'order', 'tx', 'spPr', 'marker', 'cat', 'val', 'smooth']);
    expect(serChildren('pie')).not.toContain('invertIfNegative');
  });

  it('has the same number of cat and val points (= category count) and escapes text', () => {
    const xml = buildChartXml(chart('column', { categories: ['a&b', '<c>'], series: [{ name: 's', color: '#2563EB', values: [1, 2, 3, 4] }] }));
    const root = parseXml(xml);
    const cat = findDescendants(findDescendants(root, 'cat')[0], 'ptCount')[0].attrs.val;
    const val = findDescendants(findDescendants(root, 'val')[0], 'ptCount')[0].attrs.val;
    expect(cat).toBe('2');
    expect(val).toBe('2');
    expect(xml).toContain('a&amp;b');
    expect(xml).toContain('&lt;c&gt;');
  });

  it('round-trips type, title, legend, categories, series names/colours/values', () => {
    for (const type of TYPES) {
      const original = chart(type);
      const parsed = parse(buildChartXml(original));
      expect(parsed.chartType).toBe(type);
      expect(parsed.title).toBe(original.title);
      expect(parsed.showLegend).toBe(true);
      expect(parsed.categories).toEqual(original.categories);
      const circular = type === 'pie' || type === 'doughnut';
      // pie / doughnut show the first series only (HOP renderer), so that is all a deck keeps
      const expected = circular ? original.series.slice(0, 1) : original.series;
      expect(parsed.series.map((s) => s.name)).toEqual(expected.map((s) => s.name));
      expect(parsed.series.map((s) => s.values)).toEqual(expected.map((s) => s.values));
      if (!circular) expect(parsed.series.map((s) => s.color)).toEqual(expected.map((s) => s.color));
    }
  });

  it('round-trips Korean text and XML special characters losslessly', () => {
    const original = chart('column', VARIANTS[4].patch);
    const parsed = parse(buildChartXml(original));
    expect(parsed.title).toBe(`A&B <C> "D" 'E'`);
    expect(parsed.categories).toEqual(['<x>', 'a&b', ']]>']);
    expect(parsed.series[0].name).toBe('</c:v>&');
  });

  it('maps imported area/doughnut/3-D charts onto the six slide kinds and reads sparse caches by idx', () => {
    const wrap = (group: string) =>
      `<c:chartSpace xmlns:c="x"><c:chart><c:plotArea><c:${group}><c:ser><c:idx val="0"/><c:order val="0"/>` +
      '<c:val><c:numRef><c:f>S!$B$2:$B$5</c:f><c:numCache><c:ptCount val="4"/><c:pt idx="1"><c:v>7</c:v></c:pt><c:pt idx="3"><c:v>9</c:v></c:pt></c:numCache></c:numRef></c:val>' +
      `</c:ser></c:${group}></c:plotArea></c:chart></c:chartSpace>`;
    expect(parse(wrap('areaChart')).chartType).toBe('area');
    expect(parse(wrap('area3DChart')).chartType).toBe('area');
    expect(parse(wrap('doughnutChart')).chartType).toBe('doughnut');
    expect(parse(wrap('pie3DChart')).chartType).toBe('pie');
    expect(parse(wrap('line3DChart')).chartType).toBe('line');
    expect(parse(wrap('barChart')).series[0].values).toEqual([0, 7, 0, 9]);
    // A group the six slide kinds can not draw comes back as the closest kind WITH a note, never as an empty column chart
    // (the data cases are in pptx-chart-import.test.ts).
    const scatter = parse(wrap('scatterChart'));
    expect(scatter.chartType).toBe('line');
    expect(scatter.approximated).toEqual({ reason: 'unsupported-kind', groups: ['scatterChart'] });
  });
});

describe('PPTX package with charts', () => {
  const IDS: SampleDeckId[] = ['pitch', 'report', 'lecture'];

  it('every chart part of the sample decks is schema-ordered and the package stays embedded-workbook free', async () => {
    let checked = 0;
    for (const id of IDS) {
      const entries = await readZipEntries(await writePptxBytes(createSampleDeck(id, 'ko')));
      for (const [name, data] of entries) {
        if (/^ppt\/charts\/chart\d+\.xml$/.test(name)) {
          expect(validateChartOrder(decoder.decode(data)), name).toEqual([]);
          checked += 1;
        }
        expect(name.startsWith('ppt/embeddings/'), name).toBe(false);
        expect(/^ppt\/charts\/_rels\//.test(name), name).toBe(false);
      }
    }
    expect(checked).toBeGreaterThan(0);
  });

  it('writes one chart part per chart element with the right content type and relationship', async () => {
    const deck = createSampleDeck('blank', 'ko');
    deck.slides[0].elements = TYPES.map((type, i) => chart(type, { id: `c${i}`, zIndex: i + 1 }));
    const entries = await readZipEntries(await writePptxBytes(deck));
    for (let i = 1; i <= TYPES.length; i += 1) expect(entries.has(`ppt/charts/chart${i}.xml`)).toBe(true);
    const types = decoder.decode(entries.get('[Content_Types].xml'));
    expect(types).toContain('PartName="/ppt/charts/chart4.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"');
    const rels = decoder.decode(entries.get('ppt/slides/_rels/slide1.xml.rels'));
    expect(rels.match(/relationships\/chart"/g)).toHaveLength(TYPES.length);
  });

  it('reads the written deck back with the same chart data', async () => {
    const deck = createSampleDeck('blank', 'ko');
    deck.slides[0].elements = TYPES.map((type, i) => chart(type, { id: `c${i}`, zIndex: i + 1 }));
    const restored = await readPptxBytes(await writePptxBytes(deck), 'charts.pptx');
    const charts = restored.slides[0].elements.filter((e): e is ChartElement => e.kind === 'chart');
    expect(charts.map((c) => c.chartType).sort()).toEqual([...TYPES].sort());
    for (const c of charts) {
      expect(c.title).toBe('분기 실적');
      expect(c.categories).toEqual(['1분기', '2분기', '3분기']);
    }
  });
});
