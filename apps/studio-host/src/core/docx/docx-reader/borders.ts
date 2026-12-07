import { NO_BORDER, type BorderLine, type BorderStyle, type BoxMargins } from '../model';
import { attr, firstChild, type XmlElement } from '../xml';
import { twipsToHwp } from '../units';
import { hexColor, numberAttr } from './ooxml-values';

export type BorderEdge = 'top' | 'bottom' | 'left' | 'right' | 'insideH' | 'insideV';
export type BorderSet = Partial<Record<BorderEdge, BorderLine>>;

const STYLES: Record<string, BorderStyle> = {
  nil: 'none', none: 'none', single: 'solid', thick: 'solid', double: 'double', triple: 'double',
  dotted: 'dotted', dashed: 'dashed', dashSmallGap: 'dashed', dotDash: 'dashDot', dotDotDash: 'dashDot',
  thinThickSmallGap: 'thinThick', thinThickMediumGap: 'thinThick', thinThickLargeGap: 'thinThick',
  thickThinSmallGap: 'thickThin', thickThinMediumGap: 'thickThin', thickThinLargeGap: 'thickThin',
  wave: 'wave', doubleWave: 'wave',
};

const EDGE_NAMES: Array<[BorderEdge, string[]]> = [
  ['top', ['w:top']],
  ['bottom', ['w:bottom']],
  ['left', ['w:left', 'w:start']],
  ['right', ['w:right', 'w:end']],
  ['insideH', ['w:insideH']],
  ['insideV', ['w:insideV']],
];

/** Reads `w:tblBorders` / `w:tcBorders`. Only edges present in the XML are returned. */
export function readBorderSet(container: XmlElement | null): BorderSet {
  const set: BorderSet = {};
  if (!container) return set;
  for (const [edge, names] of EDGE_NAMES) {
    const element = names.map((name) => firstChild(container, name)).find(Boolean) ?? null;
    if (element) set[edge] = readBorder(element);
  }
  return set;
}

export function readBorder(element: XmlElement): BorderLine {
  const style = STYLES[attr(element, 'w:val') ?? 'single'] ?? 'solid';
  if (style === 'none') return { ...NO_BORDER };
  const eighths = numberAttr(element, 'w:sz') ?? 4;
  // 1/8 pt -> HWPUNIT (1pt = 100 HWPUNIT); Word's minimum is 1/4 pt.
  const width = Math.max(25, Math.round(eighths * 12.5));
  return { style, width, color: hexColor(attr(element, 'w:color')) ?? '#000000' };
}

/** Reads `w:tblCellMar` / `w:tcMar` (twips) into HWPUNIT, only for edges present. */
export function readMargins(container: XmlElement | null): Partial<BoxMargins> {
  const margins: Partial<BoxMargins> = {};
  if (!container) return margins;
  const read = (names: string[]): number | undefined => {
    const element = names.map((name) => firstChild(container, name)).find(Boolean) ?? null;
    if (!element || (attr(element, 'w:type') ?? 'dxa') !== 'dxa') return undefined;
    const value = numberAttr(element, 'w:w');
    return value === undefined ? undefined : twipsToHwp(value);
  };
  const top = read(['w:top']);
  const bottom = read(['w:bottom']);
  const left = read(['w:left', 'w:start']);
  const right = read(['w:right', 'w:end']);
  if (top !== undefined) margins.top = top;
  if (bottom !== undefined) margins.bottom = bottom;
  if (left !== undefined) margins.left = left;
  if (right !== undefined) margins.right = right;
  return margins;
}
