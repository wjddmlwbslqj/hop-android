import type { ChartGrouping, ChartPartCategories, ChartPartKind, ChartPartModel, ChartPartSeries } from './chart-types';
import {
  CHARTSPACE_OPEN,
  XML_DECL,
  lineXml,
  numSourceXml,
  paletteColor,
  solidFillXml,
  strSourceXml,
  xmlText,
} from './chart-xml-primitives';

/**
 * ECMA-376 Part 1 (21.2) DrawingML chart writer.
 *
 * Every element is emitted in the order of its CT_* sequence:
 *   chartSpace : date1904, lang, roundedCorners, chart, spPr, txPr
 *   chart      : title, autoTitleDeleted, plotArea, legend, plotVisOnly, dispBlanksAs
 *   plotArea   : layout, <chart group>, catAx, valAx
 *   barChart   : barDir, grouping, varyColors, ser*, gapWidth, overlap, axId+   (grouping clustered|stacked|percentStacked)
 *   line/area  : grouping (standard|stacked|percentStacked), varyColors, ser*, [marker], axId+
 *   bar ser    : idx, order, tx, spPr, invertIfNegative, cat, val
 *   line ser   : idx, order, tx, spPr, marker, cat, val, smooth
 *   area ser   : idx, order, tx, spPr, cat, val
 *   pie ser    : idx, order, tx, dPt*, cat, val
 * Data comes either from cell formulas + caches (XLSX) or from self-contained literals (PPTX).
 */

const CAT_AX_ID = 500000001;
const VAL_AX_ID = 500000002;
const AREA_FILL_DEFAULT = '#FFFFFF';
const AREA_LINE_DEFAULT = '#E2E8F0';
const TITLE_SIZE = 1400;
const GRID_COLOR = '#E2E8F0';

export interface ChartPartResolvedStyle {
  lang: string;
  fontSizePt: number;
  areaFill: string;
  areaLine: string;
}

export function resolveChartStyle(model: ChartPartModel): ChartPartResolvedStyle {
  return {
    lang: model.style?.lang ?? 'ko-KR',
    fontSizePt: model.style?.fontSizePt ?? 12,
    areaFill: model.style?.areaFill ?? AREA_FILL_DEFAULT,
    areaLine: model.style?.areaLine ?? AREA_LINE_DEFAULT,
  };
}

function serTxXml(series: ChartPartSeries): string {
  if (series.nameRef) return `<c:tx>${strSourceXml([series.name], series.nameRef)}</c:tx>`;
  return series.name === '' ? '' : `<c:tx><c:v>${xmlText(series.name)}</c:v></c:tx>`;
}

function serHeadXml(series: ChartPartSeries, idx: number): string {
  return `<c:idx val="${idx}"/><c:order val="${idx}"/>${serTxXml(series)}`;
}

function catXml(categories: ChartPartCategories | null): string {
  if (!categories) return '';
  const source = categories.numbers
    ? numSourceXml(categories.numbers, categories.ref, categories.formatCode)
    : strSourceXml(categories.labels, categories.ref);
  return `<c:cat>${source}</c:cat>`;
}

function valXml(series: ChartPartSeries): string {
  return `<c:val>${numSourceXml(series.values, series.valueRef, series.formatCode)}</c:val>`;
}

function barSerXml(series: ChartPartSeries, idx: number, model: ChartPartModel): string {
  const fill = solidFillXml(series.color, paletteColor(idx));
  return (
    `<c:ser>${serHeadXml(series, idx)}<c:spPr>${fill}</c:spPr><c:invertIfNegative val="0"/>` +
    `${catXml(model.categories)}${valXml(series)}</c:ser>`
  );
}

function lineSerXml(series: ChartPartSeries, idx: number, model: ChartPartModel): string {
  const color = paletteColor(idx);
  const marker =
    `<c:marker><c:symbol val="circle"/><c:size val="6"/>` +
    `<c:spPr>${solidFillXml(series.color, color)}<a:ln w="9525">${solidFillXml('#FFFFFF', '#FFFFFF')}</a:ln></c:spPr></c:marker>`;
  return (
    `<c:ser>${serHeadXml(series, idx)}<c:spPr>${lineXml(28575, series.color, color)}</c:spPr>${marker}` +
    `${catXml(model.categories)}${valXml(series)}<c:smooth val="0"/></c:ser>`
  );
}

function areaSerXml(series: ChartPartSeries, idx: number, model: ChartPartModel): string {
  const color = paletteColor(idx);
  const spPr = `${solidFillXml(series.color, color, 40)}<a:ln w="22225">${solidFillXml(series.color, color)}</a:ln>`;
  return `<c:ser>${serHeadXml(series, idx)}<c:spPr>${spPr}</c:spPr>${catXml(model.categories)}${valXml(series)}</c:ser>`;
}

function pointCount(model: ChartPartModel, series: ChartPartSeries): number {
  return Math.max(model.categories?.labels.length ?? 0, series.values.length);
}

function pieSerXml(series: ChartPartSeries, idx: number, model: ChartPartModel): string {
  const points = Array.from({ length: pointCount(model, series) }, (_unused, pIdx) => {
    const color = model.pointColors?.[pIdx] ?? paletteColor(pIdx);
    return (
      `<c:dPt><c:idx val="${pIdx}"/><c:bubble3D val="0"/>` +
      `<c:spPr>${solidFillXml(color, paletteColor(pIdx))}<a:ln w="19050">${solidFillXml('#FFFFFF', '#FFFFFF')}</a:ln></c:spPr></c:dPt>`
    );
  }).join('');
  return `<c:ser>${serHeadXml(series, idx)}${points}${catXml(model.categories)}${valXml(series)}</c:ser>`;
}

function seriesXml(model: ChartPartModel): string {
  const single = model.kind === 'pie';
  const list = single ? model.series.slice(0, 1) : model.series;
  const build =
    model.kind === 'line'
      ? lineSerXml
      : model.kind === 'area'
        ? areaSerXml
        : model.kind === 'pie' || model.kind === 'doughnut'
          ? pieSerXml
          : barSerXml;
  return list.map((series, idx) => build(series, idx, model)).join('');
}

/** The `c:grouping` value: bar charts say `clustered` for the default, line and area charts say `standard`. */
function groupingValue(model: ChartPartModel): string {
  const grouping: ChartGrouping = model.grouping ?? 'clustered';
  if (grouping !== 'clustered') return grouping;
  return model.kind === 'column' || model.kind === 'bar' ? 'clustered' : 'standard';
}

const clampInt = (value: number | undefined, min: number, max: number, fallback: number): number =>
  typeof value === 'number' && Number.isFinite(value) ? Math.min(max, Math.max(min, Math.trunc(value))) : fallback;

/** `c:gapWidth` and `c:overlap` of a bar group (stacked bars must overlap 100 % or Office draws them side by side). */
function barSpacingXml(model: ChartPartModel): string {
  const stacked = (model.grouping ?? 'clustered') !== 'clustered';
  const overlap = clampInt(model.overlap, -100, 100, stacked ? 100 : 0);
  return `<c:gapWidth val="${clampInt(model.gapWidth, 0, 500, 150)}"/>${overlap !== 0 || stacked ? `<c:overlap val="${overlap}"/>` : ''}`;
}

function groupXml(model: ChartPartModel): string {
  const sers = seriesXml(model);
  const axes = `<c:axId val="${CAT_AX_ID}"/><c:axId val="${VAL_AX_ID}"/>`;
  const grouping = `<c:grouping val="${groupingValue(model)}"/>`;
  switch (model.kind) {
    case 'line':
      return `<c:lineChart>${grouping}<c:varyColors val="0"/>${sers}<c:marker val="1"/>${axes}</c:lineChart>`;
    case 'area':
      return `<c:areaChart>${grouping}<c:varyColors val="0"/>${sers}${axes}</c:areaChart>`;
    case 'pie':
      return `<c:pieChart><c:varyColors val="1"/>${sers}<c:firstSliceAng val="0"/></c:pieChart>`;
    case 'doughnut':
      return `<c:doughnutChart><c:varyColors val="1"/>${sers}<c:firstSliceAng val="0"/><c:holeSize val="50"/></c:doughnutChart>`;
    default: {
      const barDir = model.kind === 'bar' ? 'bar' : 'col';
      return `<c:barChart><c:barDir val="${barDir}"/>${grouping}<c:varyColors val="0"/>${sers}${barSpacingXml(model)}${axes}</c:barChart>`;
    }
  }
}

function axesXml(kind: ChartPartKind, labelsLow: boolean, percent: boolean): string {
  const horizontal = kind === 'bar';
  const catPos = horizontal ? 'l' : 'b';
  const valPos = horizontal ? 'b' : 'l';
  const between = kind === 'area' ? 'midCat' : 'between';
  const grid = `<c:majorGridlines><c:spPr><a:ln w="9525">${solidFillXml(GRID_COLOR, GRID_COLOR)}</a:ln></c:spPr></c:majorGridlines>`;
  const common = '<c:majorTickMark val="none"/><c:minorTickMark val="none"/>';
  const valFmt = percent ? '<c:numFmt formatCode="0%" sourceLinked="0"/>' : '<c:numFmt formatCode="General" sourceLinked="1"/>';
  const catAx =
    `<c:catAx><c:axId val="${CAT_AX_ID}"/><c:scaling><c:orientation val="${horizontal ? 'maxMin' : 'minMax'}"/></c:scaling>` +
    `<c:delete val="0"/><c:axPos val="${catPos}"/><c:numFmt formatCode="General" sourceLinked="1"/>${common}` +
    `<c:tickLblPos val="${labelsLow ? 'low' : 'nextTo'}"/><c:crossAx val="${VAL_AX_ID}"/><c:crosses val="autoZero"/>` +
    '<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>';
  const valAx =
    `<c:valAx><c:axId val="${VAL_AX_ID}"/><c:scaling><c:orientation val="minMax"/></c:scaling>` +
    `<c:delete val="0"/><c:axPos val="${valPos}"/>${grid}${valFmt}${common}` +
    `<c:tickLblPos val="nextTo"/><c:crossAx val="${CAT_AX_ID}"/><c:crosses val="${horizontal ? 'max' : 'autoZero'}"/>` +
    `<c:crossBetween val="${between}"/></c:valAx>`;
  return catAx + valAx;
}

function titleXml(title: string, lang: string): string {
  if (!title) return '<c:autoTitleDeleted val="1"/>';
  const paragraphs = title
    .split(/\r?\n/)
    .map(
      (line) =>
        `<a:p><a:pPr><a:defRPr sz="${TITLE_SIZE}" b="1"/></a:pPr><a:r><a:rPr lang="${xmlText(lang)}" sz="${TITLE_SIZE}" b="1"/><a:t>${xmlText(line)}</a:t></a:r></a:p>`,
    )
    .join('');
  return `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>${paragraphs}</c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`;
}

function hasNegative(model: ChartPartModel): boolean {
  return model.series.some((series) => series.values.some((value) => typeof value === 'number' && value < 0));
}

export function buildChartSpaceXml(model: ChartPartModel): string {
  const style = resolveChartStyle(model);
  const hasAxes = model.kind !== 'pie' && model.kind !== 'doughnut';
  const plotArea = `<c:plotArea><c:layout/>${groupXml(model)}${hasAxes ? axesXml(model.kind, hasNegative(model), model.grouping === 'percentStacked') : ''}</c:plotArea>`;
  const legend = model.showLegend ? '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>' : '';
  const chart = `<c:chart>${titleXml(model.title, style.lang)}${plotArea}${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>`;
  const spPr = `<c:spPr>${solidFillXml(style.areaFill, AREA_FILL_DEFAULT)}<a:ln w="9525">${solidFillXml(style.areaLine, AREA_LINE_DEFAULT)}</a:ln></c:spPr>`;
  const txPr =
    `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${Math.round(style.fontSizePt * 100)}"/></a:pPr>` +
    `<a:endParaRPr lang="${xmlText(style.lang)}"/></a:p></c:txPr>`;
  return (
    `${XML_DECL}${CHARTSPACE_OPEN}<c:date1904 val="0"/><c:lang val="${xmlText(style.lang)}"/><c:roundedCorners val="0"/>` +
    `${chart}${spPr}${txPr}</c:chartSpace>`
  );
}
