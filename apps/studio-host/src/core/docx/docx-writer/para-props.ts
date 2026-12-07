import type { Alignment, ParaFormat, TabStop } from '../model';
import { el, type XmlElement } from '../xml';
import { hwpToTwips, percentToAutoLine } from '../units';

const JUSTIFICATION: Record<Alignment, string | null> = {
  left: null, center: 'center', right: 'right', justify: 'both', distribute: 'distribute',
};
const TAB_LEADERS: Record<TabStop['leader'], string | null> = { none: null, dot: 'dot', hyphen: 'hyphen', underscore: 'underscore' };

export interface ParagraphPropsSpec {
  para: ParaFormat;
  pageBreakBefore: boolean;
  numbering: { numId: number; level: number } | null;
  outlineLevel: number | null;
  /** Paragraph-mark run properties (`w:pPr/w:rPr`). */
  markRunProps: XmlElement | null;
}

/**
 * `w:pPr` with children in CT_PPr order; null when the paragraph uses every
 * default. A closing `w:sectPr` is appended later (see attachSectionProperties).
 */
export function paragraphProperties(spec: ParagraphPropsSpec): XmlElement | null {
  const { para } = spec;
  const children: XmlElement[] = [];
  if (para.keepWithNext) children.push(el('w:keepNext'));
  if (para.keepLines) children.push(el('w:keepLines'));
  if (spec.pageBreakBefore) children.push(el('w:pageBreakBefore'));
  if (para.widowControl) children.push(el('w:widowControl'));
  if (spec.numbering) {
    children.push(el('w:numPr', {}, [
      el('w:ilvl', { 'w:val': spec.numbering.level }),
      el('w:numId', { 'w:val': spec.numbering.numId }),
    ]));
  }
  if (para.tabStops.length > 0) children.push(tabsElement(para.tabStops));
  const spacing = spacingElement(para);
  if (spacing) children.push(spacing);
  const indent = indentElement(para);
  if (indent) children.push(indent);
  const jc = JUSTIFICATION[para.align];
  if (jc) children.push(el('w:jc', { 'w:val': jc }));
  if (spec.outlineLevel !== null) children.push(el('w:outlineLvl', { 'w:val': spec.outlineLevel }));
  if (spec.markRunProps) children.push(spec.markRunProps);
  return children.length > 0 ? el('w:pPr', {}, children) : null;
}

function tabsElement(stops: TabStop[]): XmlElement {
  return el('w:tabs', {}, stops.map((stop) => {
    const attrs: Record<string, string | number> = { 'w:val': stop.kind };
    const leader = TAB_LEADERS[stop.leader];
    if (leader) attrs['w:leader'] = leader;
    attrs['w:pos'] = hwpToTwips(stop.position);
    return el('w:tab', attrs);
  }));
}

/** Document defaults are before=0, after=0, single line spacing; only differences are written. */
function spacingElement(para: ParaFormat): XmlElement | null {
  const attrs: Record<string, string | number> = {};
  const before = hwpToTwips(para.spaceBefore);
  const after = hwpToTwips(para.spaceAfter);
  if (before > 0) attrs['w:before'] = before;
  if (after > 0) attrs['w:after'] = after;
  const { lineSpacing } = para;
  if (lineSpacing.kind === 'percent') {
    const line = Math.max(1, percentToAutoLine(lineSpacing.percent));
    if (line !== 240) Object.assign(attrs, { 'w:line': line, 'w:lineRule': 'auto' });
  } else {
    Object.assign(attrs, { 'w:line': Math.max(1, hwpToTwips(lineSpacing.value)), 'w:lineRule': lineSpacing.kind });
  }
  return Object.keys(attrs).length > 0 ? el('w:spacing', attrs) : null;
}

/** Model indents are OOXML-like already: indentLeft for body lines, firstLine < 0 = hanging. */
function indentElement(para: ParaFormat): XmlElement | null {
  const attrs: Record<string, number> = {};
  const left = hwpToTwips(para.indentLeft);
  const right = hwpToTwips(para.indentRight);
  const first = hwpToTwips(para.firstLine);
  if (left !== 0) attrs['w:left'] = left;
  if (right !== 0) attrs['w:right'] = right;
  if (first > 0) attrs['w:firstLine'] = first;
  if (first < 0) attrs['w:hanging'] = -first;
  return Object.keys(attrs).length > 0 ? el('w:ind', attrs) : null;
}
