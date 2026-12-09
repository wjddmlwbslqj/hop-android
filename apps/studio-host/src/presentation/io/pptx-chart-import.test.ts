import { describe, expect, it } from 'vitest';
import { buildForeignPptx } from '../test-support/pptx-fixtures';
import { createSampleDeck } from '../model/sample-decks';
import { createChartElement, type ChartElement, type SlideChartGrouping } from '../model/slide-model';
import { getSlideTheme } from '../model/themes';
import { parseChartXml, buildChartXml } from './pptx-chart-xml';
import { readPptxWithReport } from './pptx-read';
import { writePptxBytes } from './pptx-write';

const THEME = getSlideTheme('clean');
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';

const lit = (tag: 'cat' | 'val' | 'xVal' | 'yVal', values: Array<string | number>): string => {
  const numeric = values.every((v) => typeof v === 'number');
  const kind = numeric ? 'numLit' : 'strLit';
  const pts = values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
  return `<c:${tag}><c:${kind}><c:ptCount val="${values.length}"/>${pts}</c:${kind}></c:${tag}>`;
};
const ser = (idx: number, name: string, cat: 'cat' | 'xVal', val: 'val' | 'yVal', cats: Array<string | number>, vals: number[]): string =>
  `<c:ser><c:idx val="${idx}"/><c:order val="${idx}"/><c:tx><c:v>${name}</c:v></c:tx>${lit(cat, cats)}${lit(val, vals)}</c:ser>`;
const space = (plot: string, title = ''): string =>
  `<c:chartSpace xmlns:c="${C}"><c:chart>${title ? `<c:title><c:tx><c:rich><a:p xmlns:a="x"><a:r><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx></c:title>` : ''}<c:plotArea>${plot}</c:plotArea><c:legend/></c:chart></c:chartSpace>`;

function parse(xml: string): NonNullable<ReturnType<typeof parseChartXml>> {
  const parsed = parseChartXml(xml);
  if (!parsed) throw new Error('chart part was not readable');
  return parsed;
}

describe('pptx-03: charts HOP cannot draw come back as the closest kind WITH their data', () => {
  const cats = ['Q1', 'Q2', 'Q3'];
  const CASES: Array<{ group: string; plot: string; kind: ChartElement['chartType'] }> = [
    { group: 'radarChart', plot: `<c:radarChart>${ser(0, 'Skill', 'cat', 'val', cats, [3, 5, 4])}</c:radarChart>`, kind: 'line' },
    { group: 'scatterChart', plot: `<c:scatterChart>${ser(0, 'Pts', 'xVal', 'yVal', [1, 2, 3], [3, 5, 4])}</c:scatterChart>`, kind: 'line' },
    { group: 'stockChart', plot: `<c:stockChart>${ser(0, 'Close', 'cat', 'val', cats, [3, 5, 4])}</c:stockChart>`, kind: 'line' },
    { group: 'bubbleChart', plot: `<c:bubbleChart>${ser(0, 'Size', 'xVal', 'yVal', [1, 2, 3], [3, 5, 4])}</c:bubbleChart>`, kind: 'column' },
    { group: 'surfaceChart', plot: `<c:surfaceChart>${ser(0, 'Z', 'cat', 'val', cats, [3, 5, 4])}</c:surfaceChart>`, kind: 'column' },
    { group: 'surface3DChart', plot: `<c:surface3DChart>${ser(0, 'Z', 'cat', 'val', cats, [3, 5, 4])}</c:surface3DChart>`, kind: 'column' },
  ];

  for (const { group, plot, kind } of CASES) {
    it(`${group} -> ${kind}, series values intact, flagged as approximated`, () => {
      const parsed = parse(space(plot, '제목'));
      expect(parsed.chartType).toBe(kind);
      expect(parsed.title).toBe('제목');
      expect(parsed.series).toHaveLength(1);
      expect(parsed.series[0].values).toEqual([3, 5, 4]);
      expect(parsed.categories).toHaveLength(3);
      expect(parsed.approximated).toEqual({ reason: 'unsupported-kind', groups: [group] });
    });
  }

  it('scatter x values become the category labels, bubble keeps its y values', () => {
    expect(parse(space(CASES[1].plot)).categories).toEqual(['1', '2', '3']);
    expect(parse(space(CASES[3].plot)).series[0].values).toEqual([3, 5, 4]);
  });

  it('a combo chart keeps every series and the first supported kind', () => {
    const plot =
      `<c:barChart><c:barDir val="col"/>${ser(0, 'Sales', 'cat', 'val', cats, [1, 2, 3])}</c:barChart>` +
      `<c:lineChart>${ser(1, 'Margin', 'cat', 'val', cats, [4, 5, 6])}</c:lineChart>`;
    const parsed = parse(space(plot));
    expect(parsed.chartType).toBe('column');
    expect(parsed.series.map((s) => s.name)).toEqual(['Sales', 'Margin']);
    expect(parsed.series.map((s) => s.values)).toEqual([[1, 2, 3], [4, 5, 6]]);
    expect(parsed.approximated?.reason).toBe('combo');
    expect(parsed.approximated?.groups).toEqual(['barChart', 'lineChart']);
  });

  it('an exactly supported chart is NOT flagged (no notice for what is lossless)', () => {
    const plot = `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${ser(0, 'S', 'cat', 'val', cats, [1, 2, 3])}</c:barChart>`;
    expect(parse(space(plot)).approximated).toBeUndefined();
  });

  it('a part with no readable group (or only an empty unsupported group) gives null instead of an empty column chart', () => {
    expect(parseChartXml(space(''))).toBeNull();
    expect(parseChartXml(space('<c:radarChart/>'))).toBeNull();
    expect(parseChartXml('<c:chartSpace xmlns:c="x"/>')).toBeNull();
    expect(parseChartXml('<not-a-chart/>')).toBeNull();
  });

  it('an empty supported chart stays an (empty) chart of its own kind', () => {
    const parsed = parse(space('<c:lineChart/>'));
    expect(parsed.chartType).toBe('line');
    expect(parsed.series).toHaveLength(1);
    expect(parsed.approximated).toBeUndefined();
  });

  it('group names that look like Object.prototype keys never hit the prototype (wire-05 family)', () => {
    for (const name of ['constructor', '__proto__', 'toString', 'hasOwnProperty']) {
      const plot = `<c:${name}/><c:barChart><c:barDir val="col"/>${ser(0, 'S', 'cat', 'val', cats, [1, 2, 3])}</c:barChart>`;
      const parsed = parse(space(plot));
      expect(parsed.chartType, name).toBe('column');
      expect(parsed.approximated, name).toBeUndefined();
    }
  });
});

describe('pptx-04: stacked / percent-stacked grouping, gap width and overlap survive the PPTX round trip', () => {
  const GROUPINGS: SlideChartGrouping[] = ['stacked', 'percentStacked'];

  function chart(type: ChartElement['chartType'], patch: Partial<ChartElement>): ChartElement {
    return createChartElement(type, THEME, 'ko', {
      title: 'T',
      categories: ['a', 'b'],
      series: [{ name: 'x', color: '#2563EB', values: [1, 2] }, { name: 'y', color: '#D24726', values: [3, 4] }],
      ...patch,
    });
  }

  for (const type of ['column', 'bar', 'line', 'area'] as const) {
    for (const grouping of GROUPINGS) {
      it(`${type} / ${grouping} is written to the part and read back`, async () => {
        const xml = buildChartXml(chart(type, { grouping }));
        expect(xml).toContain(`<c:grouping val="${grouping}"/>`);
        expect(parse(xml).grouping).toBe(grouping);

        const deck = createSampleDeck('blank', 'ko');
        deck.slides[0].elements = [chart(type, { id: 'c1', zIndex: 1, grouping })];
        const { deck: restored, report } = await readPptxWithReport(await writePptxBytes(deck), 'g.pptx');
        const back = restored.slides[0].elements.find((e): e is ChartElement => e.kind === 'chart');
        expect(back?.grouping).toBe(grouping);
        expect(back?.chartType).toBe(type);
        // the slide renderer draws the series side by side, so the user is told once (data and stacking are kept)
        expect(report.approximatedCharts).toBe(1);
      });
    }
  }

  it('gapWidth and overlap of a bar chart are kept', async () => {
    const deck = createSampleDeck('blank', 'ko');
    deck.slides[0].elements = [chart('column', { id: 'c1', zIndex: 1, gapWidth: 30, overlap: -15 })];
    const { deck: restored, report } = await readPptxWithReport(await writePptxBytes(deck), 'g.pptx');
    const back = restored.slides[0].elements.find((e): e is ChartElement => e.kind === 'chart');
    expect(back).toMatchObject({ gapWidth: 30, overlap: -15 });
    expect(report.approximatedCharts).toBe(0);
  });

  it('a plain chart gains no grouping / gap / overlap fields after a round trip', async () => {
    const deck = createSampleDeck('blank', 'ko');
    deck.slides[0].elements = [chart('column', { id: 'c1', zIndex: 1 })];
    const { deck: restored } = await readPptxWithReport(await writePptxBytes(deck), 'g.pptx');
    const back = restored.slides[0].elements.find((e): e is ChartElement => e.kind === 'chart');
    expect(back?.grouping ?? 'clustered').toBe('clustered');
    expect(back?.gapWidth).toBeUndefined();
    expect(back?.overlap).toBeUndefined();
  });

  it('save -> reopen -> save writes the same chart part (lossless)', async () => {
    const deck = createSampleDeck('blank', 'ko');
    deck.slides[0].elements = [chart('bar', { id: 'c1', zIndex: 1, grouping: 'percentStacked', gapWidth: 60, overlap: 80 })];
    const first = await readPptxWithReport(await writePptxBytes(deck), 'a.pptx');
    const second = await readPptxWithReport(await writePptxBytes(first.deck), 'b.pptx');
    const pick = (d: typeof first.deck) => d.slides[0].elements.find((e): e is ChartElement => e.kind === 'chart');
    expect(pick(second.deck)).toMatchObject({ grouping: 'percentStacked', gapWidth: 60, overlap: 80 });
    expect(buildChartXml(pick(second.deck)!)).toBe(buildChartXml(pick(first.deck)!));
  });
});

describe('pptx-03: the reader counts approximated charts and skips unreadable ones in the report', () => {
  const frame = (id: number, rId: string): string =>
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Chart ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
    '<p:xfrm><a:off x="0" y="0"/><a:ext cx="5000000" cy="3000000"/></p:xfrm>' +
    `<a:graphic><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" r:id="${rId}"/></a:graphicData></a:graphic></p:graphicFrame>`;
  const rel = (rId: string, n: number): string =>
    `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${n}.xml"/>`;

  it('one radar chart, one clean chart and one empty chart: data kept, 1 approximated, 1 skipped', async () => {
    const cats = ['a', 'b'];
    const radar = space(`<c:radarChart>${ser(0, 'R', 'cat', 'val', cats, [1, 2])}</c:radarChart>`);
    const clean = space(`<c:barChart><c:barDir val="col"/>${ser(0, 'B', 'cat', 'val', cats, [3, 4])}</c:barChart>`);
    const empty = space('');
    const bytes = await buildForeignPptx({
      slideShapes: frame(2, 'rId10') + frame(3, 'rId11') + frame(4, 'rId12'),
      slideRels: rel('rId10', 1) + rel('rId11', 2) + rel('rId12', 3),
      parts: { 'ppt/charts/chart1.xml': radar, 'ppt/charts/chart2.xml': clean, 'ppt/charts/chart3.xml': empty },
    });
    const { deck, report } = await readPptxWithReport(bytes, 'foreign.pptx');
    const charts = deck.slides[0].elements.filter((e): e is ChartElement => e.kind === 'chart');
    expect(charts.map((c) => c.chartType)).toEqual(['line', 'column']);
    expect(charts[0].series[0].values).toEqual([1, 2]);
    expect(charts[1].series[0].values).toEqual([3, 4]);
    expect(report.approximatedCharts).toBe(1);
    expect(report.skippedObjects).toBe(1);
  });

  it('a chart whose part is missing is counted as skipped', async () => {
    const bytes = await buildForeignPptx({ slideShapes: frame(2, 'rId10'), slideRels: rel('rId10', 9) });
    const { deck, report } = await readPptxWithReport(bytes, 'foreign.pptx');
    expect(deck.slides[0].elements).toHaveLength(0);
    expect(report.skippedObjects).toBe(1);
  });
});
