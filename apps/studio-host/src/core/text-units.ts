/**
 * Text unit helpers. The rhwp engine addresses text by Unicode code point (a Rust `char`), JavaScript strings by
 * UTF-16 code unit: an emoji or a rare CJK ideograph (U+20000..) is ONE engine character but TWO JS units.
 * Convert at the boundary with these helpers; never feed `string.length` / `slice` offsets to the engine.
 */

/** Number of Unicode code points (what the engine counts). A lone surrogate counts as one. */
export function codePointLength(text: string): number {
  let count = 0;
  for (let i = 0; i < text.length; i += 1) {
    const unit = text.charCodeAt(i);
    if (unit >= 0xd800 && unit <= 0xdbff && i + 1 < text.length) {
      const next = text.charCodeAt(i + 1);
      if (next >= 0xdc00 && next <= 0xdfff) i += 1;
    }
    count += 1;
  }
  return count;
}

/** The text split into code points; index = engine offset. */
export function toCodePoints(text: string): string[] {
  return Array.from(text);
}

/** `text.slice` by code point offsets. */
export function sliceCodePoints(text: string, start: number, end?: number): string {
  return Array.from(text).slice(start, end).join('');
}

/**
 * Keep at most `maxCodePoints` characters without ever cutting a surrogate pair (a lone surrogate is invalid in
 * XML and in UTF-8). Returns the text unchanged when it already fits.
 */
export function clipToCodePoints(text: string, maxCodePoints: number): string {
  if (maxCodePoints <= 0) return '';
  if (text.length <= maxCodePoints) return text;
  let units = 0;
  let count = 0;
  while (units < text.length && count < maxCodePoints) {
    const unit = text.charCodeAt(units);
    const isPair =
      unit >= 0xd800 && unit <= 0xdbff && units + 1 < text.length && (text.charCodeAt(units + 1) & 0xfc00) === 0xdc00;
    units += isPair ? 2 : 1;
    count += 1;
  }
  return text.slice(0, units);
}

/**
 * Keep at most `maxUnits` UTF-16 units (for storage limits measured in `string.length`) but never leave a
 * dangling high surrogate at the cut.
 */
export function clipToUtf16Units(text: string, maxUnits: number): string {
  if (maxUnits <= 0) return '';
  if (text.length <= maxUnits) return text;
  let end = maxUnits;
  const last = text.charCodeAt(end - 1);
  if (last >= 0xd800 && last <= 0xdbff) end -= 1;
  return text.slice(0, end);
}
