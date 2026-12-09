/**
 * Fills, lines and slide backgrounds of DrawingML shapes for the PPTX reader (pure).
 *
 * A gradient keeps its first and last stop and its direction: DrawingML `a:lin@ang` (0 = left to right, clockwise) is
 * turned back into the CSS angle the slide model uses (0deg = to top, 90deg = to the right), the inverse of
 * `cssToDrawingMlAngle` in the writer.
 */
import { attr, childElements, firstChild, type XmlElement } from '../../core/docx/xml';
import { EMU_PER_PT } from '../model/slide-model';
import { resolveColor, type SchemeColors } from './pptx-read-color';

export interface ReadGradient {
  from: string;
  to: string;
  angleDeg: number;
}

export type ReadFill =
  | { kind: 'none' }
  | { kind: 'solid'; color: string; alpha?: number }
  | { kind: 'gradient'; gradient: ReadGradient; alpha?: number };

export interface ReadLine {
  /** `none` for an explicit "no line". */
  color: string;
  widthPt: number;
  alpha?: number;
  arrow: boolean;
}

/** Theme fill styles a `p:bgRef` / `a:fillRef` points into (`a:fillStyleLst`, `a:bgFillStyleLst`). */
export interface ThemeFillStyles {
  fills: XmlElement[];
  backgrounds: XmlElement[];
}

const round2 = (value: number): number => Math.round(value * 100) / 100;

/** Inverse of the writer's `cssToDrawingMlAngle`. */
export function drawingMlToCssAngle(ang60000: number): number {
  const deg = ang60000 / 60000;
  return round2((((deg + 90) % 360) + 360) % 360);
}

function readGradient(grad: XmlElement, scheme: SchemeColors, phClr: string | undefined): ReadFill | undefined {
  const stops = childElements(firstChild(grad, 'gsLst'), 'gs')
    .map((gs) => ({ pos: Number(attr(gs, 'pos')) || 0, color: resolveColor(gs, scheme, phClr) }))
    .filter((stop): stop is { pos: number; color: NonNullable<typeof stop.color> } => Boolean(stop.color))
    .sort((a, b) => a.pos - b.pos);
  if (stops.length === 0) return undefined;
  const first = stops[0].color;
  const last = stops[stops.length - 1].color;
  const ang = Number(attr(firstChild(grad, 'lin'), 'ang'));
  // a path (radial) gradient has no direction: top to bottom is the closest linear look
  const angleDeg = firstChild(grad, 'lin') && Number.isFinite(ang) ? drawingMlToCssAngle(ang) : 180;
  const alpha = Math.min(first.alpha ?? 1, last.alpha ?? 1);
  return { kind: 'gradient', gradient: { from: first.hex, to: last.hex, angleDeg }, ...(alpha < 1 ? { alpha } : {}) };
}

/** The fill element among the children of `parent` (`a:noFill`, `a:solidFill`, `a:gradFill`, `a:pattFill`); undefined = none given. */
export function readFill(parent: XmlElement | null | undefined, scheme: SchemeColors, phClr?: string): ReadFill | undefined {
  for (const child of childElements(parent)) {
    if (child.local === 'noFill') return { kind: 'none' };
    if (child.local === 'solidFill') {
      const color = resolveColor(child, scheme, phClr);
      return color ? { kind: 'solid', color: color.hex, ...(color.alpha !== undefined ? { alpha: color.alpha } : {}) } : undefined;
    }
    if (child.local === 'gradFill') return readGradient(child, scheme, phClr);
    if (child.local === 'pattFill') {
      const color = resolveColor(firstChild(child, 'fgClr'), scheme, phClr);
      return color ? { kind: 'solid', color: color.hex } : undefined;
    }
  }
  return undefined;
}

/** `a:ln`: width, colour and arrow head; undefined when the element is absent (inherit), `color: 'none'` for "no line". */
export function readLine(ln: XmlElement | null | undefined, scheme: SchemeColors, phClr?: string): ReadLine | undefined {
  if (!ln) return undefined;
  const w = Number(attr(ln, 'w'));
  const widthPt = Number.isFinite(w) && w > 0 ? round2(w / EMU_PER_PT) : 0;
  const tail = firstChild(ln, 'tailEnd');
  const arrow = Boolean(tail) && attr(tail, 'type') !== 'none';
  const fill = readFill(ln, scheme, phClr);
  if (fill?.kind === 'none') return { color: 'none', widthPt: 0, arrow };
  if (fill?.kind === 'solid') return { color: fill.color, widthPt: widthPt || 1, arrow, ...(fill.alpha !== undefined ? { alpha: fill.alpha } : {}) };
  if (fill?.kind === 'gradient') return { color: fill.gradient.from, widthPt: widthPt || 1, arrow };
  // a line without its own colour (its colour comes from the style): the caller decides
  return { color: '', widthPt: widthPt || 1, arrow };
}

/** Theme fill style lists of a theme part's `a:fmtScheme`. */
export function readThemeFillStyles(fmtScheme: XmlElement | null | undefined): ThemeFillStyles {
  return {
    fills: childElements(firstChild(fmtScheme, 'fillStyleLst')),
    backgrounds: childElements(firstChild(fmtScheme, 'bgFillStyleLst')),
  };
}

function styleFill(style: XmlElement | undefined, scheme: SchemeColors, phClr: string | undefined): ReadFill | undefined {
  if (!style) return undefined;
  if (style.local === 'noFill') return { kind: 'none' };
  const holder = { local: 'fill', name: 'fill', attrs: {}, children: [style] } satisfies XmlElement;
  return readFill(holder, scheme, phClr);
}

/**
 * The fill of a `p:bg`: its own `p:bgPr` fill, or the theme background style a `p:bgRef` points at (`idx` 1001.. =
 * `bgFillStyleLst`, 1.. = `fillStyleLst`) tinted with the reference's colour.
 */
export function readBackgroundFill(bg: XmlElement | null | undefined, scheme: SchemeColors, styles: ThemeFillStyles): ReadFill | undefined {
  const own = firstChild(bg, 'bgPr');
  if (own) return readFill(own, scheme);
  const ref = firstChild(bg, 'bgRef');
  if (!ref) return undefined;
  const idx = Number(attr(ref, 'idx'));
  if (!Number.isFinite(idx) || idx <= 0) return { kind: 'none' };
  const phClr = resolveColor(ref, scheme)?.hex;
  const style = idx >= 1001 ? styles.backgrounds[idx - 1001] : styles.fills[idx - 1];
  const fill = styleFill(style, scheme, phClr);
  if (fill) return fill;
  return phClr ? { kind: 'solid', color: phClr } : undefined;
}

/** Colour a shape style (`p:style/a:fillRef|a:lnRef|a:fontRef`) names, and whether the style asks for a fill at all (`idx` > 0). */
export function readStyleRef(style: XmlElement | null | undefined, tag: 'fillRef' | 'lnRef' | 'fontRef', scheme: SchemeColors): string | undefined {
  const ref = firstChild(style, tag);
  if (!ref) return undefined;
  if (tag !== 'fontRef' && !(Number(attr(ref, 'idx')) > 0)) return undefined;
  return resolveColor(ref, scheme)?.hex;
}
