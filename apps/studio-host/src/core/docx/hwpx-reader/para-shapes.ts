import {
  DEFAULT_PARA_FORMAT, type Alignment, type LineSpacing, type ParaFormat, type TabLeader, type TabStop, type TabStopKind,
} from '../model';
import { attr, childElements, firstChild, type XmlElement } from '../xml';
import { flagAttr, intAttr } from './values';

export type HeadingType = 'NONE' | 'NUMBER' | 'BULLET' | 'OUTLINE';

export interface ParaShape {
  format: ParaFormat;
  heading: { type: HeadingType; idRef: number; level: number };
  pageBreakBefore: boolean;
}

const ALIGNMENTS: Record<string, Alignment> = {
  LEFT: 'left', CENTER: 'center', RIGHT: 'right', JUSTIFY: 'justify', DISTRIBUTE: 'distribute', DISTRIBUTE_SPACE: 'distribute',
};
const TAB_KINDS: Record<string, TabStopKind> = { LEFT: 'left', RIGHT: 'right', CENTER: 'center', DECIMAL: 'decimal' };
const TAB_LEADERS: Record<string, TabLeader> = {
  DOT: 'dot', CIRCLE: 'dot', SOLID: 'underscore', DASH: 'hyphen', LONG_DASH: 'hyphen', DASH_DOT: 'hyphen', DASH_DOT_DOT: 'hyphen',
};
const HWPUNITCHAR_NS = 'HwpUnitChar';

/** One measurement branch: lengths divided by `divisor` give physical HWPUNIT. */
interface Branch {
  element: XmlElement;
  divisor: 1 | 2;
}

/**
 * Picks the branch that carries lengths. The engine (like Hancom) writes the
 * internal 2x values in `hp:default` and physical values in the HwpUnitChar
 * `hp:case`; `hp:default` is exact for odd values, so it is preferred.
 */
function lengthBranch(container: XmlElement): Branch {
  const switchElement = firstChild(container, 'hp:switch');
  const fallback = firstChild(switchElement, 'hp:default');
  if (fallback) return { element: fallback, divisor: 2 };
  const unitCase = childElements(switchElement ?? container, 'hp:case')
    .find((node) => (attr(node, 'hp:required-namespace') ?? '').includes(HWPUNITCHAR_NS));
  if (unitCase) return { element: unitCase, divisor: 1 };
  return { element: container, divisor: 2 };
}

/** `hh:paraProperties` + `hh:tabProperties` resolved into model paragraph formats. */
export class ParaShapes {
  private readonly shapes = new Map<number, ParaShape>();

  constructor(refList: XmlElement | null) {
    const tabs = readTabProperties(firstChild(refList, 'hh:tabProperties'));
    const container = firstChild(refList, 'hh:paraProperties');
    for (const paraPr of container ? childElements(container, 'hh:paraPr') : []) {
      this.shapes.set(intAttr(paraPr, 'id', -1), readParaPr(paraPr, tabs));
    }
  }

  get(id: string | undefined): ParaShape {
    const shape = this.shapes.get(Number.parseInt(id ?? '', 10));
    if (shape) return { ...shape, format: { ...shape.format, tabStops: [...shape.format.tabStops] } };
    return { format: { ...DEFAULT_PARA_FORMAT, tabStops: [] }, heading: { type: 'NONE', idRef: 0, level: 0 }, pageBreakBefore: false };
  }
}

function readParaPr(paraPr: XmlElement, tabs: Map<number, TabStop[]>): ParaShape {
  const branch = lengthBranch(paraPr);
  const margin = firstChild(branch.element, 'hh:margin');
  const length = (name: string): number => Math.round(intAttr(firstChild(margin, name), 'value') / branch.divisor);
  const left = length('hc:left');
  const indent = length('hc:intent');
  const breakSetting = firstChild(paraPr, 'hh:breakSetting');
  // HWP keeps the first line at `left` and pulls body lines in by a negative indent;
  // the model (like OOXML) keeps body lines at indentLeft and moves the first line.
  const format: ParaFormat = {
    align: ALIGNMENTS[attr(firstChild(paraPr, 'hh:align'), 'horizontal') ?? ''] ?? 'justify',
    indentLeft: indent < 0 ? left - indent : left,
    indentRight: length('hc:right'),
    firstLine: indent,
    spaceBefore: Math.max(0, length('hc:prev')),
    spaceAfter: Math.max(0, length('hc:next')),
    lineSpacing: readLineSpacing(firstChild(branch.element, 'hh:lineSpacing'), branch.divisor),
    keepWithNext: flagAttr(breakSetting, 'keepWithNext'),
    keepLines: flagAttr(breakSetting, 'keepLines'),
    widowControl: flagAttr(breakSetting, 'widowOrphan'),
    tabStops: tabs.get(intAttr(paraPr, 'tabPrIDRef', 0)) ?? [],
  };
  return { format, heading: readHeading(paraPr), pageBreakBefore: flagAttr(breakSetting, 'pageBreakBefore') };
}

function readLineSpacing(element: XmlElement | null, divisor: 1 | 2): LineSpacing {
  const type = attr(element, 'type') ?? 'PERCENT';
  const value = intAttr(element, 'value', 160);
  if (type === 'FIXED') return { kind: 'exact', value: Math.max(1, Math.round(value / divisor)) };
  if (type === 'AT_LEAST' || type === 'MINIMUM') return { kind: 'atLeast', value: Math.max(1, Math.round(value / divisor)) };
  // BETWEEN_LINES (extra space between lines) has no OOXML equivalent; keep single spacing.
  if (type !== 'PERCENT') return { kind: 'percent', percent: 100 };
  return { kind: 'percent', percent: Math.max(1, value) };
}

function readHeading(paraPr: XmlElement): ParaShape['heading'] {
  const switchElement = firstChild(paraPr, 'hp:switch');
  const heading = firstChild(paraPr, 'hh:heading')
    ?? childElements(switchElement ?? paraPr, 'hp:case').map((node) => firstChild(node, 'hh:heading')).find(Boolean)
    ?? firstChild(firstChild(switchElement, 'hp:default'), 'hh:heading');
  const type = attr(heading, 'type');
  return {
    type: type === 'NUMBER' || type === 'BULLET' || type === 'OUTLINE' ? type : 'NONE',
    idRef: intAttr(heading, 'idRef', 0),
    level: Math.max(0, intAttr(heading, 'level', 0)),
  };
}

function readTabProperties(container: XmlElement | null): Map<number, TabStop[]> {
  const result = new Map<number, TabStop[]>();
  for (const tabPr of container ? childElements(container, 'hh:tabPr') : []) {
    const stops: TabStop[] = [];
    for (const item of tabItems(tabPr)) {
      const position = Math.round(intAttr(item.element, 'pos', -1) / item.divisor);
      if (position < 0) continue;
      stops.push({
        position,
        kind: TAB_KINDS[attr(item.element, 'type') ?? ''] ?? 'left',
        leader: TAB_LEADERS[attr(item.element, 'leader') ?? ''] ?? 'none',
      });
    }
    result.set(intAttr(tabPr, 'id', -1), stops.sort((a, b) => a.position - b.position));
  }
  return result;
}

/** Tab items are either direct children or wrapped in a switch like paragraph margins. */
function tabItems(tabPr: XmlElement): Array<{ element: XmlElement; divisor: 1 | 2 }> {
  const items: Array<{ element: XmlElement; divisor: 1 | 2 }> = [];
  for (const child of childElements(tabPr)) {
    if (child.name === 'hh:tabItem') items.push({ element: child, divisor: 2 });
    else if (child.name === 'hp:switch') {
      const branch = lengthBranch({ name: 'wrapper', attrs: {}, children: [child] });
      const item = firstChild(branch.element, 'hh:tabItem');
      if (item) items.push({ element: item, divisor: branch.divisor });
    }
  }
  return items;
}
