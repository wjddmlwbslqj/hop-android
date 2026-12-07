import type { BorderLine, BorderStyle, BoxBorders, Color } from '../model';
import { el, type XmlElement } from '../xml';
import { hwpToMm } from '../units';

export interface BorderFillSpec {
  borders: BoxBorders;
  fill: Color | null;
}

/** The 16 line widths HWPX accepts (mm); the engine snaps to the nearest one. */
const BORDER_WIDTHS_MM = [0.1, 0.12, 0.15, 0.2, 0.25, 0.3, 0.4, 0.5, 0.6, 0.7, 1.0, 1.5, 2.0, 3.0, 4.0, 5.0];

// HWPX's DASH/DOT names are swapped relative to their look (engine parser note),
// so a dotted Word border maps to "DASH" and a dashed one to "DOT".
const LINE_TYPES: Record<BorderStyle, string> = {
  none: 'NONE', solid: 'SOLID', double: 'DOUBLE_SLIM', dotted: 'DASH', dashed: 'DOT', dashDot: 'DASH_DOT',
  thickThin: 'THICK_SLIM', thinThick: 'SLIM_THICK', wave: 'WAVE',
};

function widthString(line: BorderLine): string {
  const mm = hwpToMm(line.width);
  let best = BORDER_WIDTHS_MM[0];
  for (const candidate of BORDER_WIDTHS_MM) {
    if (Math.abs(candidate - mm) < Math.abs(best - mm)) best = candidate;
  }
  return `${best === Math.trunc(best) ? best.toFixed(1) : String(best)} mm`;
}

function borderElement(name: string, line: BorderLine): XmlElement {
  if (line.style === 'none') return el(name, { type: 'NONE', width: '0.1 mm', color: '#000000' });
  return el(name, { type: LINE_TYPES[line.style], width: widthString(line), color: line.color });
}

export function borderFillKey(spec: BorderFillSpec): string {
  const { top, bottom, left, right } = spec.borders;
  const line = (value: BorderLine): string => (value.style === 'none' ? 'none' : `${value.style}/${widthString(value)}/${value.color}`);
  return [line(left), line(right), line(top), line(bottom), spec.fill ?? 'none'].join('|');
}

/** Builds `<hh:borderFill>` (ids are 1-based in HWPX). */
export function buildBorderFill(id: number, spec: BorderFillSpec): XmlElement {
  const children: XmlElement[] = [
    el('hh:slash', { type: 'NONE', Crooked: 0, isCounter: 0 }),
    el('hh:backSlash', { type: 'NONE', Crooked: 0, isCounter: 0 }),
    borderElement('hh:leftBorder', spec.borders.left),
    borderElement('hh:rightBorder', spec.borders.right),
    borderElement('hh:topBorder', spec.borders.top),
    borderElement('hh:bottomBorder', spec.borders.bottom),
    el('hh:diagonal', { type: 'SOLID', width: '0.1 mm', color: '#000000' }),
  ];
  if (spec.fill) {
    children.push(el('hc:fillBrush', {}, [el('hc:winBrush', { faceColor: spec.fill, hatchColor: '#999999', alpha: 0 })]));
  }
  return el('hh:borderFill', { id, threeD: 0, shadow: 0, centerLine: 'NONE', breakCellSeparateLine: 0 }, children);
}
