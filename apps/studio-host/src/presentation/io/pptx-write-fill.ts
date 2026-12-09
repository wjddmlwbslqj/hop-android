/**
 * Colour, fill, line and number helpers of the PPTX slide writer (pure). Every number that reaches an attribute is
 * clamped to the range of its schema type, so a NaN or an out-of-range value from an import or an AI draft can not
 * produce a part PowerPoint would have to repair.
 */
import { EMU_PER_PT } from '../model/slide-model';
import { hex6 } from './pptx-parts-xml';

/** ST_TextFontSize is 100..400000 (hundredths of a point). */
export const MIN_FONT_HUNDREDTHS = 100;
export const MAX_FONT_HUNDREDTHS = 400_000;
/** ST_LineWidth is 0..20116800 EMU. */
const MAX_LINE_EMU = 20_116_800;
/** ST_PositiveFixedPercentage: 0..100000 (thousandths of a percent). */
const FULL_ALPHA = 100_000;

export const finiteOr = (value: number | undefined, fallback: number): number =>
  typeof value === 'number' && Number.isFinite(value) ? value : fallback;

export const clamp = (value: number, min: number, max: number): number => Math.min(max, Math.max(min, value));

/** Points -> EMU; a non-finite value is 0 (never "NaN" in an attribute). */
export function emu(pt: number | undefined): number {
  return Math.round(finiteOr(pt, 0) * EMU_PER_PT);
}

/** `sz` of an `a:rPr`: hundredths of a point inside the schema range; 16 pt when the model has no usable size. */
export function fontHundredths(fontSize: number | undefined): number {
  return clamp(Math.round(finiteOr(fontSize, 16) * 100), MIN_FONT_HUNDREDTHS, MAX_FONT_HUNDREDTHS);
}

/** `w` of an `a:ln` in EMU. */
export function lineEmu(widthPt: number | undefined): number {
  return clamp(emu(widthPt), 0, MAX_LINE_EMU);
}

/** Model opacity (0..1, undefined = opaque) -> `a:alpha` value, or undefined when the colour stays opaque. */
export function alphaOf(opacity: number | undefined): number | undefined {
  if (typeof opacity !== 'number' || !Number.isFinite(opacity) || opacity >= 1) return undefined;
  return clamp(Math.round(opacity * FULL_ALPHA), 0, FULL_ALPHA);
}

/** `<a:srgbClr>` with an optional `<a:alpha>` child. */
export function colorXml(color: string | undefined, fallback: string, alpha?: number): string {
  const val = hex6(color, fallback);
  return alpha === undefined ? `<a:srgbClr val="${val}"/>` : `<a:srgbClr val="${val}"><a:alpha val="${alpha}"/></a:srgbClr>`;
}

export function solidFillXml(color: string | undefined, fallback: string, alpha?: number): string {
  return `<a:solidFill>${colorXml(color, fallback, alpha)}</a:solidFill>`;
}

/** HOP gradients use the CSS convention (0deg = to top, 90deg = to the right); DrawingML `a:lin@ang` counts clockwise from "to the right". */
export function cssToDrawingMlAngle(cssDeg: number): number {
  const deg = (((finiteOr(cssDeg, 180) - 90) % 360) + 360) % 360;
  return Math.round(deg * 60000);
}

export interface GradientModel {
  from: string;
  to: string;
  angleDeg: number;
}

export function gradientFillXml(gradient: GradientModel, fallbackFrom: string, fallbackTo: string, alpha?: number): string {
  return (
    `<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0">${colorXml(gradient.from, fallbackFrom, alpha)}</a:gs>` +
    `<a:gs pos="100000">${colorXml(gradient.to, fallbackTo, alpha)}</a:gs></a:gsLst>` +
    `<a:lin ang="${cssToDrawingMlAngle(gradient.angleDeg)}" scaled="0"/></a:gradFill>`
  );
}

/** `<a:ln>` for a visible stroke, or the explicit "no line" element. */
export function lineXml(stroke: string | undefined, widthPt: number | undefined, fallback: string, alpha?: number, tail = ''): string {
  const visible = stroke && stroke !== 'none' && finiteOr(widthPt, 0) > 0;
  return visible
    ? `<a:ln w="${lineEmu(widthPt)}">${solidFillXml(stroke, fallback, alpha)}${tail}</a:ln>`
    : '<a:ln><a:noFill/></a:ln>';
}
