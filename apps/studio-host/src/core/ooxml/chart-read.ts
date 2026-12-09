import { attr, childElements, firstChild, parseXml, textContent, type XmlElement } from '../docx/xml';
import type { ChartApproximation, ChartGrouping, ChartPartKind, ParsedChart, ParsedChartSeries } from './chart-types';

type GroupKind = (group: XmlElement) => ChartPartKind;

const barKind: GroupKind = (group) => (attr(firstChild(group, 'barDir'), 'val') === 'bar' ? 'bar' : 'column');

/**
 * DrawingML chart groups the readers understand, mapped to the neutral kind. A Map on purpose: element names come from
 * the file, and `GROUP_KINDS['constructor']` must not find anything.
 */
const GROUP_KINDS = new Map<string, GroupKind>([
  ['barChart', barKind],
  ['bar3DChart', barKind],
  ['lineChart', () => 'line'],
  ['line3DChart', () => 'line'],
  ['areaChart', () => 'area'],
  ['area3DChart', () => 'area'],
  ['pieChart', () => 'pie'],
  ['pie3DChart', () => 'pie'],
  ['ofPieChart', () => 'pie'],
  ['doughnutChart', () => 'doughnut'],
]);

/** Groups with no neutral kind: the closest kind that keeps the data (see `ChartApproximation`). */
const APPROXIMATE_KINDS = new Map<string, ChartPartKind>([
  ['radarChart', 'line'],
  ['scatterChart', 'line'],
  ['stockChart', 'line'],
  ['bubbleChart', 'column'],
  ['surfaceChart', 'column'],
  ['surface3DChart', 'column'],
]);

/** Groups whose series carry `c:xVal` / `c:yVal` instead of `c:cat` / `c:val`. */
const XY_GROUPS = new Set(['scatterChart', 'bubbleChart']);

interface ParsedPoints {
  texts: string[];
  numbers: Array<number | null>;
}

/** Reads `c:pt` children honouring `c:ptCount` and the sparse `idx` attribute (Office omits blank cells). */
function readPoints(cache: XmlElement | null | undefined): ParsedPoints {
  const pts = childElements(cache, 'pt');
  const declared = Number(attr(firstChild(cache, 'ptCount'), 'val'));
  let count = Number.isFinite(declared) && declared >= 0 ? Math.floor(declared) : 0;
  for (const pt of pts) count = Math.max(count, (Number(pt.attrs.idx) || 0) + 1);
  count = Math.min(count, 100000);
  const texts: string[] = Array.from({ length: count }, () => '');
  const numbers: Array<number | null> = Array.from({ length: count }, () => null);
  pts.forEach((pt, order) => {
    const parsedIdx = Number(pt.attrs.idx);
    const idx = Number.isInteger(parsedIdx) && parsedIdx >= 0 && parsedIdx < count ? parsedIdx : order;
    if (idx >= count) return;
    const raw = textContent(firstChild(pt, 'v'));
    texts[idx] = raw;
    const num = Number.parseFloat(raw);
    numbers[idx] = Number.isFinite(num) ? num : null;
  });
  return { texts, numbers };
}

interface DataSource {
  ref?: string;
  points: ParsedPoints;
  formatCode?: string;
  numeric: boolean;
}

function readSource(holder: XmlElement | null): DataSource {
  const empty: DataSource = { points: { texts: [], numbers: [] }, numeric: false };
  if (!holder) return empty;
  const candidates: Array<[string, string, boolean]> = [
    ['strRef', 'strCache', false],
    ['numRef', 'numCache', true],
    ['multiLvlStrRef', 'multiLvlStrCache', false],
  ];
  for (const [refTag, cacheTag, numeric] of candidates) {
    const ref = firstChild(holder, refTag);
    if (!ref) continue;
    const cache = firstChild(ref, cacheTag);
    const level = cacheTag === 'multiLvlStrCache' ? firstChild(cache, 'lvl') : cache;
    return {
      ref: textContent(firstChild(ref, 'f')).trim() || undefined,
      points: readPoints(level),
      formatCode: numeric ? textContent(firstChild(cache, 'formatCode')) || undefined : undefined,
      numeric,
    };
  }
  const strLit = firstChild(holder, 'strLit');
  if (strLit) return { points: readPoints(strLit), numeric: false };
  const numLit = firstChild(holder, 'numLit');
  if (numLit) {
    return { points: readPoints(numLit), formatCode: textContent(firstChild(numLit, 'formatCode')) || undefined, numeric: true };
  }
  return empty;
}

function readColor(ser: XmlElement): string | undefined {
  const spPr = firstChild(ser, 'spPr');
  const fill = firstChild(spPr, 'solidFill') ?? firstChild(firstChild(spPr, 'ln'), 'solidFill');
  const val = attr(firstChild(fill, 'srgbClr'), 'val');
  return val && /^[0-9a-fA-F]{6}$/.test(val) ? `#${val.toUpperCase()}` : undefined;
}

function readSeries(ser: XmlElement, xy = false): ParsedChartSeries {
  const tx = firstChild(ser, 'tx');
  const nameSource = readSource(tx);
  const directName = firstChild(tx, 'v');
  const name = directName ? textContent(directName) : nameSource.points.texts[0] ?? '';
  // scatter / bubble: x values are the category labels, y values the values (`c:val` is accepted for hand-made parts)
  const cat = readSource(firstChild(ser, xy ? 'xVal' : 'cat'));
  const val = readSource((xy ? firstChild(ser, 'yVal') : null) ?? firstChild(ser, 'val'));
  return {
    name,
    nameRef: nameSource.ref,
    color: readColor(ser),
    catRef: cat.ref,
    valRef: val.ref,
    formatCode: val.formatCode,
    categories: cat.points.texts,
    categoriesNumeric: cat.numeric,
    values: val.points.numbers,
  };
}

function readTitle(chart: XmlElement | null): string {
  const title = firstChild(chart, 'title');
  if (!title) return '';
  const tx = firstChild(title, 'tx');
  const rich = firstChild(tx, 'rich');
  if (rich) {
    return childElements(rich, 'p')
      .map((p) => childElements(p).map((run) => textContent(firstChild(run, 't'))).join(''))
      .join('\n')
      .trim();
  }
  return readSource(tx).points.texts.join('').trim();
}

function groupSeries(group: XmlElement): ParsedChartSeries[] {
  const xy = XY_GROUPS.has(group.local);
  return childElements(group, 'ser').map((ser) => readSeries(ser, xy));
}

/** `c:grouping` of a bar / line / area group: only the stacked kinds are worth keeping, plain charts stay clean. */
function readGrouping(group: XmlElement): Exclude<ChartGrouping, 'clustered'> | undefined {
  const val = attr(firstChild(group, 'grouping'), 'val');
  return val === 'stacked' || val === 'percentStacked' ? val : undefined;
}

const DEFAULT_GAP_WIDTH = 150;
/** Stacked bars overlap completely; the writer adds this when the model has no explicit overlap. */
const STACKED_OVERLAP = 100;

function readBoundedInt(group: XmlElement, tag: string, min: number, max: number): number | undefined {
  const raw = attr(firstChild(group, tag), 'val');
  if (raw === undefined) return undefined;
  const n = Math.trunc(Number(raw));
  return Number.isFinite(n) ? Math.min(max, Math.max(min, n)) : undefined;
}

function approximationOf(supported: XmlElement[], approximate: XmlElement[], names: string[]): ChartApproximation | undefined {
  if (supported.length === 0 && approximate.length === 0) return undefined;
  const lead = supported[0] ?? approximate[0];
  const kind = supported[0] ? GROUP_KINDS.get(lead.local)!(lead) : APPROXIMATE_KINDS.get(lead.local)!;
  if (supported.length === 1 && approximate.length === 0) return undefined;
  const series = [...supported, ...approximate].flatMap(groupSeries);
  return { reason: supported.length === 0 ? 'unsupported-kind' : 'combo', kind, series, groups: names };
}

/** Parses a `c:chartSpace` part. Never throws for well-formed XML; unsupported charts give `kind: null` (+ `approximation`). */
export function parseChartSpaceXml(rawXml: string): ParsedChart {
  const root = parseXml(rawXml);
  const chart = firstChild(root, 'chart');
  const plotArea = firstChild(chart, 'plotArea');
  const groups = childElements(plotArea).filter((node) => GROUP_KINDS.has(node.local) || APPROXIMATE_KINDS.has(node.local));
  const supported = groups.filter((node) => GROUP_KINDS.has(node.local));
  const approximate = groups.filter((node) => !GROUP_KINDS.has(node.local));
  const group = supported[0];
  const approximation = approximationOf(supported, approximate, groups.map((node) => node.local));
  const result: ParsedChart = {
    kind: group ? GROUP_KINDS.get(group.local)!(group) : null,
    title: readTitle(chart),
    hasLegend: Boolean(firstChild(chart, 'legend')),
    series: group ? groupSeries(group) : [],
  };
  if (group) {
    const grouping = readGrouping(group);
    const gapWidth = readBoundedInt(group, 'gapWidth', 0, 500);
    const overlap = readBoundedInt(group, 'overlap', -100, 100);
    if (grouping) result.grouping = grouping;
    // values equal to the default ARE "absent" in the model (see ChartPartModel), so a re-save writes the same part
    if (gapWidth !== undefined && gapWidth !== DEFAULT_GAP_WIDTH) result.gapWidth = gapWidth;
    if (overlap !== undefined && overlap !== (grouping ? STACKED_OVERLAP : 0)) result.overlap = overlap;
  }
  if (approximation) result.approximation = approximation;
  return result;
}
