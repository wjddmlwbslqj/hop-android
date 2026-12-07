import { NO_BORDER, type BorderLine, type BorderStyle, type BoxBorders, type Color } from '../model';
import { attr, childElements, firstChild, type XmlElement } from '../xml';
import { hwpxColor, intAttr, mmWidthToHwp } from './values';

export interface BorderFill {
  borders: BoxBorders;
  fill: Color | null;
}

// Inverse of the HWPX writer's table: HWPX DASH/DOT names are swapped relative
// to their look, so "DASH" reads as dotted and "DOT" as dashed.
const LINE_STYLES: Record<string, BorderStyle> = {
  SOLID: 'solid', DASH: 'dotted', DOT: 'dashed', CIRCLE: 'dotted', LONG_DASH: 'dashed',
  DASH_DOT: 'dashDot', DASH_DOT_DOT: 'dashDot', DOUBLE_SLIM: 'double', SLIM_THICK_SLIM: 'double',
  THICK_SLIM: 'thickThin', SLIM_THICK: 'thinThick', WAVE: 'wave', DOUBLE_WAVE: 'wave',
  THICK_3D: 'solid', THICK_3D_REVERS_LI: 'solid', '3D': 'solid', '3D_REVERS_LI': 'solid',
};

const EMPTY: BorderFill = Object.freeze({
  borders: Object.freeze({ top: NO_BORDER, bottom: NO_BORDER, left: NO_BORDER, right: NO_BORDER }),
  fill: null,
}) as BorderFill;

/** `hh:borderFills` (1-based ids) resolved into model borders and solid fills. */
export class BorderFills {
  private readonly entries = new Map<number, BorderFill>();

  constructor(refList: XmlElement | null) {
    const container = firstChild(refList, 'hh:borderFills');
    for (const borderFill of container ? childElements(container, 'hh:borderFill') : []) {
      this.entries.set(intAttr(borderFill, 'id', -1), readBorderFill(borderFill));
    }
  }

  get(id: string | undefined): BorderFill {
    return this.entries.get(Number.parseInt(id ?? '', 10)) ?? EMPTY;
  }
}

function readBorderFill(borderFill: XmlElement): BorderFill {
  const brush = firstChild(firstChild(borderFill, 'hc:fillBrush'), 'hc:winBrush');
  return {
    borders: {
      top: readLine(firstChild(borderFill, 'hh:topBorder')),
      bottom: readLine(firstChild(borderFill, 'hh:bottomBorder')),
      left: readLine(firstChild(borderFill, 'hh:leftBorder')),
      right: readLine(firstChild(borderFill, 'hh:rightBorder')),
    },
    fill: hwpxColor(attr(brush, 'faceColor')),
  };
}

function readLine(element: XmlElement | null): BorderLine {
  const style = LINE_STYLES[attr(element, 'type') ?? 'NONE'];
  if (!element || !style) return { ...NO_BORDER };
  return {
    style,
    width: Math.max(1, mmWidthToHwp(attr(element, 'width'))),
    color: hwpxColor(attr(element, 'color')) ?? '#000000',
  };
}
