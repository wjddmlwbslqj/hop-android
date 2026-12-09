import { escapeXml as escapeXmlText } from '../core/docx/xml';

/**
 * Tiny pure helpers shared by every SVG string builder (charts, slide shapes, text layers).
 * Builders never concatenate untrusted text or colors into markup without going through these.
 */

/** Escapes text for use in an XML text node OR a double/single-quoted attribute value (illegal XML 1.0 characters are dropped). */
export function escapeXml(value: unknown): string {
  return escapeXmlText(String(value ?? ''));
}

/** Escapes a value for a double-quoted attribute (apostrophes stay literal, e.g. in font-family stacks). */
export function escapeAttr(value: unknown): string {
  return escapeXml(value).replace(/&apos;/g, "'");
}

/**
 * Conservative CSS color whitelist: #rgb/#rgba/#rrggbb/#rrggbbaa, rgb()/rgba()/hsl()/hsla() with plain numbers,
 * and bare color keywords (letters only, e.g. "red", "transparent", "none"). Anything else (url(), var(), calc(),
 * quotes, semicolons, angle brackets, expressions) is rejected.
 */
const SAFE_COLOR = /^(?:#(?:[0-9a-f]{3,4}|[0-9a-f]{6}|[0-9a-f]{8})|(?:rgb|hsl)a?\(\s*[\d.]+%?\s*(?:,\s*[\d.]+%?\s*){2,3}\)|[a-z]{3,24})$/i;

export function isSafeColor(value: unknown): value is string {
  return typeof value === 'string' && SAFE_COLOR.test(value.trim());
}

/** Returns `value` (trimmed) when it is a safe color, otherwise `fallback`. */
export function safeColor(value: unknown, fallback: string): string {
  return isSafeColor(value) ? value.trim() : fallback;
}

/** Compact, deterministic number formatting for SVG attributes (max 2 decimals, never "-0", never NaN). */
export function num(value: number): string {
  if (!Number.isFinite(value)) return '0';
  const rounded = Math.round(value * 100) / 100;
  return String(Object.is(rounded, -0) ? 0 : rounded);
}

export function finiteNumber(value: unknown, fallback = 0): number {
  return typeof value === 'number' && Number.isFinite(value) ? value : fallback;
}

/** Serializes an attribute map. `undefined` values are skipped; numbers go through num(). */
export function attrs(map: Record<string, string | number | undefined>): string {
  let out = '';
  for (const [key, value] of Object.entries(map)) {
    if (value === undefined) continue;
    out += ` ${key}="${typeof value === 'number' ? num(value) : escapeAttr(value)}"`;
  }
  return out;
}

/** Keeps only characters that are valid in an SVG/XML id token. */
export function safeId(value: string): string {
  const cleaned = value.replace(/[^A-Za-z0-9_-]/g, '_');
  return cleaned || 'x';
}

/** First `max` Unicode code points (never splits a surrogate pair). */
export function clipText(value: string, max: number): string {
  const chars = Array.from(value);
  return chars.length <= max ? value : chars.slice(0, max).join('');
}

export const SVG_NS = 'http://www.w3.org/2000/svg';

/** Font stack used when SVG is rasterized through <img> (page @font-face fonts are NOT visible there). */
export const SVG_FONT_STACK =
  "'맑은 고딕','Malgun Gothic','Apple SD Gothic Neo','Noto Sans KR','Noto Sans CJK KR','Pretendard',sans-serif";
