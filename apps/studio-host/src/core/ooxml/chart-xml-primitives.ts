import { escapeXml } from '../docx/xml';
import { CHART_PART_PALETTE } from './chart-types';

export const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

export const CHARTSPACE_OPEN =
  '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">';

/** The one shared XML 1.0 sanitizer (`core/docx/xml.ts`), kept under its historical chart-layer name. */
export { stripIllegalXmlChars as stripInvalidXmlChars } from '../docx/xml';

/** Escape user supplied text (titles, category labels, series names, formulas) for element/attribute use. */
export function xmlText(text: string): string {
  return escapeXml(String(text ?? ''));
}

/** `#rrggbb` / `RRGGBB` -> `RRGGBB`; anything else -> fallback. */
export function hexNoHash(color: string | undefined, fallback: string): string {
  const clean = (color ?? '').replace('#', '').trim().toUpperCase();
  return /^[0-9A-F]{6}$/.test(clean) ? clean : fallback.replace('#', '').toUpperCase();
}

export function paletteColor(index: number): string {
  return CHART_PART_PALETTE[index % CHART_PART_PALETTE.length];
}

/** Finite number -> lexical xsd:double, otherwise null (the point is omitted). */
export function numLexical(value: number | null | undefined): string | null {
  return typeof value === 'number' && Number.isFinite(value) ? String(value) : null;
}

function strPts(labels: readonly (string | null)[]): string {
  return labels
    .map((label, idx) => (label === null ? '' : `<c:pt idx="${idx}"><c:v>${xmlText(label)}</c:v></c:pt>`))
    .join('');
}

function numPts(values: ReadonlyArray<number | null>): string {
  return values
    .map((value, idx) => {
      const lexical = numLexical(value);
      return lexical === null ? '' : `<c:pt idx="${idx}"><c:v>${lexical}</c:v></c:pt>`;
    })
    .join('');
}

/** `c:strRef` (with `c:strCache`) when a formula is known, else the self-contained `c:strLit`. */
export function strSourceXml(labels: readonly (string | null)[], ref?: string): string {
  const body = `<c:ptCount val="${labels.length}"/>${strPts(labels)}`;
  return ref
    ? `<c:strRef><c:f>${xmlText(ref)}</c:f><c:strCache>${body}</c:strCache></c:strRef>`
    : `<c:strLit>${body}</c:strLit>`;
}

/** `c:numRef` (with `c:numCache`) when a formula is known, else the self-contained `c:numLit`. */
export function numSourceXml(values: ReadonlyArray<number | null>, ref?: string, formatCode = 'General'): string {
  const body = `<c:formatCode>${xmlText(formatCode)}</c:formatCode><c:ptCount val="${values.length}"/>${numPts(values)}`;
  return ref
    ? `<c:numRef><c:f>${xmlText(ref)}</c:f><c:numCache>${body}</c:numCache></c:numRef>`
    : `<c:numLit>${body}</c:numLit>`;
}

export function solidFillXml(color: string, fallback: string, alphaPercent?: number): string {
  const hex = hexNoHash(color, fallback);
  if (alphaPercent === undefined) return `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
  return `<a:solidFill><a:srgbClr val="${hex}"><a:alpha val="${Math.round(alphaPercent * 1000)}"/></a:srgbClr></a:solidFill>`;
}

export function lineXml(widthEmu: number, color: string, fallback: string): string {
  return `<a:ln w="${widthEmu}" cap="rnd">${solidFillXml(color, fallback)}<a:round/></a:ln>`;
}
