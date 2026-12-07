import type { Color } from '../model';
import { attr, type XmlElement } from '../xml';
import { parseMeasure } from '../units';

/** `w:val` of an on/off property: absent element = undefined, `<w:b/>` = true. */
export function onOff(element: XmlElement | null): boolean | undefined {
  if (!element) return undefined;
  const value = attr(element, 'w:val');
  if (value === undefined) return true;
  return !['0', 'false', 'off', 'none'].includes(value.toLowerCase());
}

/** ST_OnOff attribute value (e.g. `w:default="1"`). */
export function isTrueFlag(value: string | undefined): boolean {
  return value !== undefined && ['1', 'true', 'on'].includes(value.toLowerCase());
}

export function valAttr(element: XmlElement | null): string | undefined {
  return attr(element, 'w:val');
}

export function numberAttr(element: XmlElement | null, name: string): number | undefined {
  return parseMeasure(attr(element, name));
}

/** Normalizes 'FF0000' / '#ff0000' to '#FF0000'; 'auto' and invalid values -> null. */
export function hexColor(value: string | undefined): Color | null {
  if (!value) return null;
  const clean = value.trim().replace(/^#/, '');
  if (!/^[0-9a-fA-F]{6}$/.test(clean)) return null;
  return `#${clean.toUpperCase()}`;
}

const HIGHLIGHT_COLORS: Record<string, Color> = {
  black: '#000000',
  blue: '#0000FF',
  cyan: '#00FFFF',
  green: '#00FF00',
  magenta: '#FF00FF',
  red: '#FF0000',
  yellow: '#FFFF00',
  white: '#FFFFFF',
  darkBlue: '#000080',
  darkCyan: '#008080',
  darkGreen: '#008000',
  darkMagenta: '#800080',
  darkRed: '#800000',
  darkYellow: '#808000',
  darkGray: '#808080',
  lightGray: '#C0C0C0',
};

export function highlightColor(name: string | undefined): Color | null {
  if (!name || name === 'none') return null;
  return HIGHLIGHT_COLORS[name] ?? null;
}

/** Fill color of a `w:shd` element (fill attribute, or the pattern color for solid fills). */
export function shadingFill(shd: XmlElement | null): Color | null | undefined {
  if (!shd) return undefined;
  const pattern = attr(shd, 'w:val');
  if (pattern === 'solid') return hexColor(attr(shd, 'w:color')) ?? '#000000';
  if (pattern === 'nil') return null;
  return hexColor(attr(shd, 'w:fill'));
}

/** Maps symbol-font private-use code points (U+F0xx) to visible Unicode equivalents. */
export function normalizeSymbolChar(char: string, font: string | undefined): string {
  const code = char.codePointAt(0) ?? 0;
  const low = code >= 0xf000 && code <= 0xf0ff ? code - 0xf000 : code;
  const family = (font ?? '').toLowerCase();
  if (family.includes('wingdings')) return WINGDINGS[low] ?? '■';
  if (family.includes('symbol')) return SYMBOL[low] ?? (code >= 0xf000 ? '•' : char);
  if (code >= 0xf000 && code <= 0xf0ff) return SYMBOL[low] ?? '•';
  return char;
}

const SYMBOL: Record<number, string> = {
  0xb7: '•', 0xa7: '▪', 0xa8: '◆', 0xd8: '➢', 0xe0: '◊', 0x6f: '○', 0x2d: '−', 0xae: '→',
};

const WINGDINGS: Record<number, string> = {
  0xa7: '■', 0xa8: '◆', 0x6c: '●', 0x6e: '■', 0x71: '❑', 0x75: '◆', 0x76: '❖', 0xd8: '➢',
  0xfc: '✓', 0xfb: '✗', 0xe0: '➢', 0x9f: '•', 0xa1: '○', 0x77: '◆', 0xa0: '▪',
};
