import type { Alignment, TabLeader, TabStop, TabStopKind } from '../model';
import { attr, childElements, firstChild, type XmlElement } from '../xml';
import { twipsToHwp } from '../units';
import { isTrueFlag, numberAttr, onOff, valAttr } from './ooxml-values';
import { parseRunProps, type RunProps } from './run-props';

export type LineRule = 'auto' | 'exact' | 'atLeast';

export interface NumPr {
  numId?: string;
  level?: number;
}

/** Partial paragraph properties (lengths already in HWPUNIT). */
export interface ParaProps {
  align?: Alignment;
  indentLeft?: number;
  indentRight?: number;
  firstLine?: number;
  spaceBefore?: number;
  spaceAfter?: number;
  /** Raw `w:line` value (240ths of a line for auto, twips otherwise) and its rule. */
  line?: { value: number; rule: LineRule };
  keepWithNext?: boolean;
  keepLines?: boolean;
  widowControl?: boolean;
  pageBreakBefore?: boolean;
  contextualSpacing?: boolean;
  outlineLevel?: number;
  numPr?: NumPr;
  tabs?: TabStop[];
  /** Run properties of the paragraph mark (`w:pPr/w:rPr`). */
  markRun?: RunProps;
}

const ALIGNMENTS: Record<string, Alignment> = {
  left: 'left', start: 'left', center: 'center', right: 'right', end: 'right',
  both: 'justify', justify: 'justify', distribute: 'distribute', thaiDistribute: 'distribute',
  lowKashida: 'justify', mediumKashida: 'justify', highKashida: 'justify',
};

/** Word's "auto" spacing for HTML-style paragraphs (14pt). */
const AUTO_SPACING_TWIPS = 280;

export function parseParagraphProps(pPr: XmlElement | null): ParaProps {
  const props: ParaProps = {};
  if (!pPr) return props;
  const jc = valAttr(firstChild(pPr, 'w:jc'));
  if (jc && ALIGNMENTS[jc]) props.align = ALIGNMENTS[jc];
  readIndent(firstChild(pPr, 'w:ind'), props);
  readSpacing(firstChild(pPr, 'w:spacing'), props);
  props.keepWithNext = onOff(firstChild(pPr, 'w:keepNext'));
  props.keepLines = onOff(firstChild(pPr, 'w:keepLines'));
  props.widowControl = onOff(firstChild(pPr, 'w:widowControl'));
  props.pageBreakBefore = onOff(firstChild(pPr, 'w:pageBreakBefore'));
  props.contextualSpacing = onOff(firstChild(pPr, 'w:contextualSpacing'));
  const outline = numberAttr(firstChild(pPr, 'w:outlineLvl'), 'w:val');
  if (outline !== undefined) props.outlineLevel = outline;
  props.numPr = readNumPr(firstChild(pPr, 'w:numPr'));
  const tabs = firstChild(pPr, 'w:tabs');
  if (tabs) props.tabs = readTabs(tabs);
  const markRun = firstChild(pPr, 'w:rPr');
  if (markRun) props.markRun = parseRunProps(markRun);
  for (const key of Object.keys(props) as Array<keyof ParaProps>) {
    if (props[key] === undefined) delete props[key];
  }
  return props;
}

function readIndent(ind: XmlElement | null, props: ParaProps): void {
  if (!ind) return;
  const left = numberAttr(ind, 'w:left') ?? numberAttr(ind, 'w:start');
  const right = numberAttr(ind, 'w:right') ?? numberAttr(ind, 'w:end');
  const hanging = numberAttr(ind, 'w:hanging');
  const firstLine = numberAttr(ind, 'w:firstLine');
  if (left !== undefined) props.indentLeft = twipsToHwp(left);
  if (right !== undefined) props.indentRight = twipsToHwp(right);
  if (hanging !== undefined) props.firstLine = -twipsToHwp(hanging);
  else if (firstLine !== undefined) props.firstLine = twipsToHwp(firstLine);
}

function readSpacing(spacing: XmlElement | null, props: ParaProps): void {
  if (!spacing) return;
  const before = isTrueFlag(attr(spacing, 'w:beforeAutospacing'))
    ? AUTO_SPACING_TWIPS : numberAttr(spacing, 'w:before');
  const after = isTrueFlag(attr(spacing, 'w:afterAutospacing'))
    ? AUTO_SPACING_TWIPS : numberAttr(spacing, 'w:after');
  if (before !== undefined) props.spaceBefore = twipsToHwp(before);
  if (after !== undefined) props.spaceAfter = twipsToHwp(after);
  const line = numberAttr(spacing, 'w:line');
  if (line !== undefined) {
    const rule = attr(spacing, 'w:lineRule');
    props.line = { value: line, rule: rule === 'exact' || rule === 'atLeast' ? rule : 'auto' };
  }
}

function readNumPr(numPr: XmlElement | null): NumPr | undefined {
  if (!numPr) return undefined;
  const result: NumPr = {};
  const numId = valAttr(firstChild(numPr, 'w:numId'));
  const level = numberAttr(firstChild(numPr, 'w:ilvl'), 'w:val');
  if (numId !== undefined) result.numId = numId;
  if (level !== undefined) result.level = Math.max(0, Math.min(8, level));
  return result;
}

const TAB_KINDS: Record<string, TabStopKind> = {
  left: 'left', start: 'left', center: 'center', right: 'right', end: 'right', decimal: 'decimal',
};
const TAB_LEADERS: Record<string, TabLeader> = {
  dot: 'dot', middleDot: 'dot', hyphen: 'hyphen', underscore: 'underscore', heavy: 'underscore',
};

function readTabs(tabs: XmlElement): TabStop[] {
  const stops: TabStop[] = [];
  for (const tab of childElements(tabs, 'w:tab')) {
    const kind = TAB_KINDS[valAttr(tab) ?? ''];
    const position = numberAttr(tab, 'w:pos');
    if (!kind || position === undefined || position < 0) continue;
    stops.push({ position: twipsToHwp(position), kind, leader: TAB_LEADERS[attr(tab, 'w:leader') ?? ''] ?? 'none' });
  }
  return stops.sort((a, b) => a.position - b.position);
}

/** Applies `top` over `base`. numPr and paragraph-mark run props merge field by field. */
export function mergeParaProps(base: ParaProps, top: ParaProps): ParaProps {
  const merged: ParaProps = { ...base, ...top };
  if (base.numPr && top.numPr) merged.numPr = { ...base.numPr, ...top.numPr };
  if (base.markRun && top.markRun) merged.markRun = { ...base.markRun, ...top.markRun };
  return merged;
}
