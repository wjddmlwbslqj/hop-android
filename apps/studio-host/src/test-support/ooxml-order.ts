/**
 * Test-only ECMA-376 schema-order checker for the OOXML parts HOP writes.
 *
 * The tables are hand-copied from the CT_* sequences of ISO/IEC 29500-4 (transitional) so a test can
 * fail on an element that is out of order or not allowed at that position (the class of bug that
 * makes PowerPoint/Excel "repair" a file) without needing xmllint or the XSDs.
 * Only elements HOP emits are listed; elements without a table are not inspected.
 */
import { childElements, parseXml, type XmlElement } from '../core/docx/xml';

type OrderTable = Record<string, readonly string[]>;

const CHART_GROUPS = ['barChart', 'bar3DChart', 'lineChart', 'line3DChart', 'areaChart', 'area3DChart', 'pieChart', 'pie3DChart', 'doughnutChart', 'ofPieChart', 'scatterChart', 'radarChart', 'bubbleChart', 'stockChart', 'surfaceChart', 'surface3DChart'] as const;
const AXES = ['valAx', 'catAx', 'dateAx', 'serAx'] as const;

/** child name lists in schema sequence order, keyed by element local name (`ser` is keyed by parent: `ser@barChart`). */
export const CHART_ORDER: OrderTable = {
  chartSpace: ['date1904', 'lang', 'roundedCorners', 'AlternateContent', 'style', 'clrMapOvr', 'pivotSource', 'protection', 'chart', 'spPr', 'txPr', 'externalData', 'printSettings', 'userShapes', 'extLst'],
  chart: ['title', 'autoTitleDeleted', 'pivotFmts', 'view3D', 'floor', 'sideWall', 'backWall', 'plotArea', 'legend', 'plotVisOnly', 'dispBlanksAs', 'showDLblsOverMax', 'extLst'],
  title: ['tx', 'layout', 'overlay', 'spPr', 'txPr', 'extLst'],
  legend: ['legendPos', 'legendEntry', 'layout', 'overlay', 'spPr', 'txPr', 'extLst'],
  plotArea: ['layout', ...CHART_GROUPS, ...AXES, 'dTable', 'spPr', 'extLst'],
  barChart: ['barDir', 'grouping', 'varyColors', 'ser', 'dLbls', 'gapWidth', 'overlap', 'serLines', 'axId', 'extLst'],
  lineChart: ['grouping', 'varyColors', 'ser', 'dLbls', 'dropLines', 'hiLowLines', 'upDownBars', 'marker', 'smooth', 'axId', 'extLst'],
  areaChart: ['grouping', 'varyColors', 'ser', 'dLbls', 'dropLines', 'axId', 'extLst'],
  pieChart: ['varyColors', 'ser', 'dLbls', 'firstSliceAng', 'extLst'],
  doughnutChart: ['varyColors', 'ser', 'dLbls', 'firstSliceAng', 'holeSize', 'extLst'],
  'ser@barChart': ['idx', 'order', 'tx', 'spPr', 'invertIfNegative', 'pictureOptions', 'dPt', 'dLbls', 'trendline', 'errBars', 'cat', 'val', 'shape', 'extLst'],
  'ser@lineChart': ['idx', 'order', 'tx', 'spPr', 'marker', 'dPt', 'dLbls', 'trendline', 'errBars', 'cat', 'val', 'smooth', 'extLst'],
  'ser@areaChart': ['idx', 'order', 'tx', 'spPr', 'pictureOptions', 'dPt', 'dLbls', 'trendline', 'errBars', 'cat', 'val', 'extLst'],
  'ser@pieChart': ['idx', 'order', 'tx', 'spPr', 'explosion', 'dPt', 'dLbls', 'cat', 'val', 'extLst'],
  'ser@doughnutChart': ['idx', 'order', 'tx', 'spPr', 'explosion', 'dPt', 'dLbls', 'cat', 'val', 'extLst'],
  dPt: ['idx', 'invertIfNegative', 'marker', 'bubble3D', 'explosion', 'spPr', 'pictureOptions', 'extLst'],
  marker: ['symbol', 'size', 'spPr', 'extLst'],
  catAx: ['axId', 'scaling', 'delete', 'axPos', 'majorGridlines', 'minorGridlines', 'title', 'numFmt', 'majorTickMark', 'minorTickMark', 'tickLblPos', 'spPr', 'txPr', 'crossAx', 'crosses', 'crossesAt', 'auto', 'lblAlgn', 'lblOffset', 'tickLblSkip', 'tickMarkSkip', 'noMultiLvlLbl', 'extLst'],
  valAx: ['axId', 'scaling', 'delete', 'axPos', 'majorGridlines', 'minorGridlines', 'title', 'numFmt', 'majorTickMark', 'minorTickMark', 'tickLblPos', 'spPr', 'txPr', 'crossAx', 'crosses', 'crossesAt', 'crossBetween', 'majorUnit', 'minorUnit', 'dispUnits', 'extLst'],
  scaling: ['logBase', 'orientation', 'max', 'min', 'extLst'],
  majorGridlines: ['spPr'],
  strRef: ['f', 'strCache', 'extLst'],
  numRef: ['f', 'numCache', 'extLst'],
  strCache: ['ptCount', 'pt', 'extLst'],
  strLit: ['ptCount', 'pt', 'extLst'],
  numCache: ['formatCode', 'ptCount', 'pt', 'extLst'],
  numLit: ['formatCode', 'ptCount', 'pt', 'extLst'],
  pt: ['v'],
};

/** Elements that hold exactly one of several alternatives (xsd:choice). */
const CHART_CHOICES: Record<string, readonly string[]> = {
  cat: ['multiLvlStrRef', 'numRef', 'numLit', 'strRef', 'strLit'],
  val: ['numRef', 'numLit'],
  tx: ['strRef', 'v', 'rich'],
};

/** Elements that must be present when their parent is present (minOccurs=1 children). */
const CHART_REQUIRED: Record<string, readonly string[]> = {
  chartSpace: ['chart'],
  chart: ['plotArea'],
  barChart: ['barDir', 'axId'],
  lineChart: ['grouping', 'axId'],
  catAx: ['axId', 'scaling', 'axPos', 'crossAx'],
  valAx: ['axId', 'scaling', 'axPos', 'crossAx'],
  'ser@barChart': ['idx', 'order'],
  'ser@lineChart': ['idx', 'order'],
  'ser@areaChart': ['idx', 'order'],
  'ser@pieChart': ['idx', 'order'],
  'ser@doughnutChart': ['idx', 'order'],
  dPt: ['idx'],
};

export const DRAWING_ORDER: OrderTable = {
  wsDr: ['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor'],
  twoCellAnchor: ['from', 'to', 'sp', 'grpSp', 'graphicFrame', 'cxnSp', 'pic', 'contentPart', 'clientData'],
  from: ['col', 'colOff', 'row', 'rowOff'],
  to: ['col', 'colOff', 'row', 'rowOff'],
  graphicFrame: ['nvGraphicFramePr', 'xfrm', 'graphic'],
  nvGraphicFramePr: ['cNvPr', 'cNvGraphicFramePr'],
};

export const WORKSHEET_ORDER: OrderTable = {
  worksheet: ['sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'],
};

/** `plotArea` holds a choice of chart groups followed by a choice of axes: members of one choice share a rank. */
function rankOf(key: string, allowed: readonly string[], name: string): number {
  if (key !== 'plotArea') return allowed.indexOf(name);
  if (name === 'layout') return 0;
  if ((CHART_GROUPS as readonly string[]).includes(name)) return 1;
  if ((AXES as readonly string[]).includes(name)) return 2;
  return allowed.indexOf(name) + 10;
}

function describePath(path: string[], el: XmlElement): string {
  return [...path, el.local].join('/');
}

function checkSequence(el: XmlElement, key: string, table: OrderTable, path: string[], errors: string[]): void {
  const allowed = table[key];
  if (!allowed) return;
  let lastIdx = -1;
  for (const child of childElements(el)) {
    const known = allowed.includes(child.local);
    const idx = known ? rankOf(key, allowed, child.local) : -1;
    const where = describePath(path, el);
    if (!known) {
      errors.push(`${where}: <${child.local}> is not allowed here (allowed: ${allowed.join(', ')})`);
      continue;
    }
    if (idx < lastIdx) errors.push(`${where}: <${child.local}> is out of order`);
    lastIdx = Math.max(lastIdx, idx);
  }
}

function checkRequired(el: XmlElement, key: string, path: string[], errors: string[]): void {
  for (const name of CHART_REQUIRED[key] ?? []) {
    if (!childElements(el, name).length) errors.push(`${describePath(path, el)}: missing required <${name}>`);
  }
}

function checkChoice(el: XmlElement, path: string[], errors: string[]): void {
  const options = CHART_CHOICES[el.local];
  if (!options) return;
  const kids = childElements(el);
  if (kids.length !== 1 || !options.includes(kids[0].local)) {
    errors.push(`${describePath(path, el)}: expected exactly one of ${options.join('|')}, got [${kids.map((k) => k.local).join(', ')}]`);
  }
}

function visit(el: XmlElement, parent: XmlElement | null, table: OrderTable, path: string[], errors: string[], chart: boolean): void {
  const key = el.local === 'ser' && parent ? `ser@${parent.local}` : el.local;
  checkSequence(el, key, table, path, errors);
  if (chart) {
    checkRequired(el, key, path, errors);
    if (el.local === 'cat' || el.local === 'val' || (el.local === 'tx' && parent?.local === 'ser')) checkChoice(el, path, errors);
  }
  for (const child of childElements(el)) visit(child, el, table, [...path, el.local], errors, chart);
}

function run(xml: string, table: OrderTable, chart: boolean): string[] {
  const errors: string[] = [];
  visit(parseXml(xml), null, table, [], errors, chart);
  return errors;
}

/** Violations of the DrawingML chart (`c:chartSpace`) element order/choices; empty = conforming. */
export function validateChartOrder(xml: string): string[] {
  const errors = run(xml, CHART_ORDER, true);
  const root = parseXml(xml);
  if (childElements(root, 'externalData').length) errors.push('chartSpace: <externalData> must be absent for self-contained charts');
  return errors;
}

/** Violations of the spreadsheet drawing (`xdr:wsDr`) element order. */
export function validateDrawingOrder(xml: string): string[] {
  return run(xml, DRAWING_ORDER, false);
}

/** Violations of the `worksheet` child order (only the first level is checked). */
export function validateWorksheetOrder(xml: string): string[] {
  const root = parseXml(xml);
  const errors: string[] = [];
  checkSequence(root, 'worksheet', WORKSHEET_ORDER, [], errors);
  return errors;
}
