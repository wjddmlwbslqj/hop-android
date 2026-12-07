import type { Color, ImageFormat } from '../model';
import { attr, type XmlElement } from '../xml';
import { HWPUNIT_PER_INCH } from '../units';

export function intAttr(element: XmlElement | null | undefined, name: string, fallback = 0): number {
  const value = Number.parseInt(attr(element, name) ?? '', 10);
  return Number.isFinite(value) ? value : fallback;
}

/** Offsets may be written as unsigned 32-bit values; map them back to signed. */
export function signedAttr(element: XmlElement | null | undefined, name: string): number {
  const value = intAttr(element, name);
  return value >= 0x80000000 ? value - 0x100000000 : value;
}

/** OWPML booleans are written as "1"/"0" (older producers: "true"/"false"). */
export function flagAttr(element: XmlElement | null | undefined, name: string): boolean {
  const value = attr(element, name);
  return value === '1' || value === 'true';
}

/** '#rrggbb' -> '#RRGGBB'; 'none', empty and malformed values -> null. ARGB keeps the RGB part. */
export function hwpxColor(value: string | undefined): Color | null {
  const clean = (value ?? '').trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(clean)) return `#${clean.toUpperCase()}`;
  if (/^[0-9a-fA-F]{8}$/.test(clean)) return `#${clean.slice(2).toUpperCase()}`;
  return null;
}

/** Border widths are written as "0.12 mm". */
export function mmWidthToHwp(value: string | undefined): number {
  const mm = Number.parseFloat(value ?? '');
  return Number.isFinite(mm) && mm > 0 ? Math.round((mm / 25.4) * HWPUNIT_PER_INCH) : 0;
}

/** Sniffs the embedded binary; the manifest media type is only a fallback. */
export function detectImageFormat(bytes: Uint8Array, mediaType: string, path: string): ImageFormat | null {
  const at = (index: number): number => bytes[index] ?? -1;
  if (at(0) === 0x89 && at(1) === 0x50 && at(2) === 0x4e && at(3) === 0x47) return 'png';
  if (at(0) === 0xff && at(1) === 0xd8 && at(2) === 0xff) return 'jpeg';
  if (at(0) === 0x47 && at(1) === 0x49 && at(2) === 0x46) return 'gif';
  if (at(0) === 0x42 && at(1) === 0x4d) return 'bmp';
  if ((at(0) === 0x49 && at(1) === 0x49 && at(2) === 0x2a) || (at(0) === 0x4d && at(1) === 0x4d && at(3) === 0x2a)) return 'tiff';
  if (at(0) === 0x01 && at(1) === 0 && at(2) === 0 && at(3) === 0 && at(41) === 0x45 && at(42) === 0x4d && at(43) === 0x46) return 'emf';
  if ((at(0) === 0xd7 && at(1) === 0xcd && at(2) === 0xc6 && at(3) === 0x9a) || ((at(0) === 1 || at(0) === 2) && at(1) === 0 && at(2) === 9)) {
    return 'wmf';
  }
  const hint = `${mediaType} ${path}`.toLowerCase();
  if (hint.includes('emf')) return 'emf';
  if (hint.includes('wmf')) return 'wmf';
  return null;
}
