import type { BorderLine, BorderStyle, BoxMargins } from '../model';
import { el, type XmlElement } from '../xml';
import { hwpToTwips } from '../units';

const BORDER_STYLES: Record<BorderStyle, string> = {
  none: 'nil', solid: 'single', double: 'double', dotted: 'dotted', dashed: 'dashed',
  dashDot: 'dotDash', thickThin: 'thickThinSmallGap', thinThick: 'thinThickSmallGap', wave: 'wave',
};

/** Border width in eighths of a point (1pt = 100 HWPUNIT); Word accepts 2..96. */
function eighthPoints(width: number): number {
  return Math.min(96, Math.max(2, Math.round(width / 12.5)));
}

/** One border edge (`w:top`, `w:left`, ...); `none` is written as `nil` so styles cannot add a line. */
export function borderElement(name: string, line: BorderLine): XmlElement {
  if (line.style === 'none') return el(name, { 'w:val': 'nil' });
  return el(name, {
    'w:val': BORDER_STYLES[line.style],
    'w:sz': eighthPoints(line.width),
    'w:space': 0,
    'w:color': line.color.replace(/^#/, '').toUpperCase(),
  });
}

/** `w:tblCellMar` / `w:tcMar` in CT_TcMar order: top, left, bottom, right. */
export function marginsElement(name: string, margins: BoxMargins): XmlElement {
  const side = (edge: string, value: number): XmlElement => el(`w:${edge}`, { 'w:w': Math.max(0, hwpToTwips(value)), 'w:type': 'dxa' });
  return el(name, {}, [
    side('top', margins.top),
    side('left', margins.left),
    side('bottom', margins.bottom),
    side('right', margins.right),
  ]);
}
