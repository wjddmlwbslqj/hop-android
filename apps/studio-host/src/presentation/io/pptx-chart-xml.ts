import { attr, childElements, escapeXml, firstChild, parseXml, textContent } from '../../core/docx/xml';
import type { ChartElement, SlideChartSeries, SlideChartType } from '../model/slide-model';

const DEFAULT_PALETTE = ['#D24726', '#2563EB', '#059669', '#D97706', '#7C3AED', '#0891B2'];

function hexNoHash(color: string | undefined, fallback = '2563EB'): string {
  const clean = (color ?? '').replace('#', '').trim().toUpperCase();
  return /^[0-9A-F]{6}$/.test(clean) ? clean : fallback;
}

function buildCategoriesXml(categories: string[]): string {
  const pts = categories
    .map((cat, idx) => `<c:pt idx="${idx}"><c:v>${escapeXml(cat)}</c:v></c:pt>`)
    .join('');
  return `<c:cat><c:strLit><c:ptCount val="${categories.length}"/>${pts}</c:strLit></c:cat>`;
}

function buildValuesXml(values: number[], categoriesCount: number): string {
  const len = Math.max(categoriesCount, values.length);
  const pts = Array.from({ length: len }, (_v, idx) => {
    const val = Number.isFinite(values[idx]) ? values[idx] : 0;
    return `<c:pt idx="${idx}"><c:v>${val}</c:v></c:pt>`;
  }).join('');
  return `<c:val><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${len}"/>${pts}</c:numLit></c:val>`;
}

export function buildChartXml(chart: ChartElement): string {
  const cats = chart.categories.length ? chart.categories : ['항목 1'];
  const series = chart.series.length
    ? chart.series
    : [{ name: '계열 1', color: DEFAULT_PALETTE[0], values: cats.map(() => 0) }];

  const seriesXml = series.map((s, idx) => {
    const colorHex = hexNoHash(s.color, DEFAULT_PALETTE[idx % DEFAULT_PALETTE.length]);
    const dpXml = chart.chartType === 'pie'
      ? cats.map((_c, cIdx) => `<c:dPt><c:idx val="${cIdx}"/><c:invertIfNegative val="0"/><c:spPr><a:solidFill><a:srgbClr val="${DEFAULT_PALETTE[cIdx % DEFAULT_PALETTE.length].replace('#', '')}"/></a:solidFill></c:spPr></c:dPt>`).join('')
      : '';
    const lineSpPr = chart.chartType === 'line'
      ? `<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="${colorHex}"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="6"/></c:marker>`
      : `<c:spPr><a:solidFill><a:srgbClr val="${colorHex}"/></a:solidFill></c:spPr>`;
    return `<c:ser><c:idx val="${idx}"/><c:order val="${idx}"/><c:tx><c:v>${escapeXml(s.name)}</c:v></c:tx>${chart.chartType === 'line' ? '' : '<c:invertIfNegative val="0"/>'}${lineSpPr}${dpXml}${buildCategoriesXml(cats)}${buildValuesXml(s.values, cats.length)}</c:ser>`;
  }).join('');

  let plotAreaBody = '';
  if (chart.chartType === 'pie') {
    plotAreaBody = `<c:pieChart><c:varyColors val="1"/>${seriesXml}<c:firstSliceAng val="0"/></c:pieChart>`;
  } else if (chart.chartType === 'line') {
    plotAreaBody = `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${seriesXml}<c:marker val="1"/><c:axId val="1001"/><c:axId val="1002"/></c:lineChart><c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:tickLblPos val="nextTo"/><c:crossAx val="1002"/><c:crosses val="autoZero"/></c:catAx><c:valAx><c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:tickLblPos val="nextTo"/><c:crossAx val="1001"/><c:crosses val="autoZero"/></c:valAx>`;
  } else {
    const barDir = chart.chartType === 'bar' ? 'bar' : 'col';
    plotAreaBody = `<c:barChart><c:barDir val="${barDir}"/><c:grouping val="clustered"/><c:varyColors val="0"/>${seriesXml}<c:gapWidth val="150"/><c:axId val="1001"/><c:axId val="1002"/></c:barChart><c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${barDir === 'bar' ? 'l' : 'b'}"/><c:tickLblPos val="nextTo"/><c:crossAx val="1002"/><c:crosses val="autoZero"/></c:catAx><c:valAx><c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${barDir === 'bar' ? 'b' : 'l'}"/><c:majorGridlines/><c:tickLblPos val="nextTo"/><c:crossAx val="1001"/><c:crosses val="autoZero"/></c:valAx>`;
  }

  const titleXml = chart.title
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ko-KR" sz="1400" b="1"/><a:t>${escapeXml(chart.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`
    : '<c:autoTitleDeleted val="1"/>';
  const legendXml = chart.showLegend
    ? '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>'
    : '';

  return [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
    '<c:lang val="ko-KR"/>',
    '<c:roundedCorners val="0"/>',
    `<c:chart>${titleXml}<c:plotArea><c:layout/>${plotAreaBody}</c:plotArea>${legendXml}<c:plotVisOnly val="1"/></c:chart>`,
    '</c:chartSpace>',
  ].join('');
}

export function parseChartXml(rawXml: string): Pick<ChartElement, 'chartType' | 'title' | 'categories' | 'series' | 'showLegend'> {
  const root = parseXml(rawXml);
  const chartNode = firstChild(root, 'chart');
  const titleNode = firstChild(chartNode, 'title');
  const title = titleNode ? textContent(titleNode).trim() : '';
  const showLegend = Boolean(firstChild(chartNode, 'legend'));
  const plotArea = firstChild(chartNode, 'plotArea');

  let chartType: SlideChartType = 'column';
  let typeNode = firstChild(plotArea, 'barChart');
  if (typeNode) {
    const barDir = attr(firstChild(typeNode, 'barDir'), 'val');
    chartType = barDir === 'bar' ? 'bar' : 'column';
  } else if ((typeNode = firstChild(plotArea, 'lineChart'))) {
    chartType = 'line';
  } else if ((typeNode = firstChild(plotArea, 'pieChart') ?? firstChild(plotArea, 'doughnutChart'))) {
    chartType = 'pie';
  }

  let categories: string[] = [];
  const series: SlideChartSeries[] = [];

  for (const ser of childElements(typeNode, 'ser')) {
    const idx = series.length;
    const txNode = firstChild(ser, 'tx');
    const serName = textContent(firstChild(firstChild(txNode, 'strRef'), 'strCache') ?? txNode).trim() || `계열 ${idx + 1}`;
    const spPr = firstChild(ser, 'spPr');
    const solidFill = firstChild(spPr, 'solidFill') ?? firstChild(firstChild(spPr, 'ln'), 'solidFill');
    const clrVal = attr(firstChild(solidFill, 'srgbClr'), 'val');
    const color = clrVal ? `#${clrVal.toUpperCase()}` : DEFAULT_PALETTE[idx % DEFAULT_PALETTE.length];

    if (categories.length === 0) {
      const catNode = firstChild(ser, 'cat');
      const cache = firstChild(firstChild(catNode, 'strRef'), 'strCache')
        ?? firstChild(firstChild(catNode, 'numRef'), 'numCache')
        ?? firstChild(catNode, 'strLit');
      categories = childElements(cache, 'pt').map((pt) => textContent(firstChild(pt, 'v')));
    }

    const valNode = firstChild(ser, 'val');
    const valCache = firstChild(firstChild(valNode, 'numRef'), 'numCache') ?? firstChild(valNode, 'numLit');
    const values = childElements(valCache, 'pt').map((pt) => Number.parseFloat(textContent(firstChild(pt, 'v'))) || 0);
    series.push({ name: serName, color, values });
  }

  return {
    chartType,
    title,
    categories: categories.length ? categories : ['항목 1'],
    series: series.length ? series : [{ name: '계열 1', color: DEFAULT_PALETTE[0], values: [0] }],
    showLegend,
  };
}
