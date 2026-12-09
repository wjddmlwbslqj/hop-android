/** Character classes used by the slide text wrapper (simplified UAX #14 / CSS `word-break: normal` for CJK). */

/** Collapsible CSS whitespace (NBSP is intentionally NOT included). */
export function isSpaceChar(ch: string): boolean {
  return ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r' || ch === '\f';
}

/**
 * Characters after which / before which a line may break without a space: Hangul, Han ideographs, kana,
 * CJK symbols and fullwidth forms. Browsers wrap Korean text between any two syllables by default.
 */
export function isWrapAnywhere(ch: string): boolean {
  const cp = ch.codePointAt(0) ?? 0;
  return (
    (cp >= 0x1100 && cp <= 0x11ff) || // Hangul Jamo
    (cp >= 0x2e80 && cp <= 0x303f) || // CJK radicals, symbols and punctuation
    (cp >= 0x3040 && cp <= 0x30ff) || // Hiragana, Katakana
    (cp >= 0x3130 && cp <= 0x318f) || // Hangul compatibility Jamo
    (cp >= 0x3190 && cp <= 0x33ff) || // Kanbun, CJK strokes, enclosed CJK, CJK compatibility
    (cp >= 0x3400 && cp <= 0x4dbf) || // CJK Extension A
    (cp >= 0x4e00 && cp <= 0x9fff) || // CJK Unified Ideographs
    (cp >= 0xa960 && cp <= 0xa97f) || // Hangul Jamo Extended-A
    (cp >= 0xac00 && cp <= 0xd7ff) || // Hangul syllables + Jamo Extended-B
    (cp >= 0xf900 && cp <= 0xfaff) || // CJK compatibility ideographs
    (cp >= 0xff00 && cp <= 0xffef) || // Halfwidth and fullwidth forms
    (cp >= 0x20000 && cp <= 0x2fa1f) // CJK extensions B..F, compatibility supplement
  );
}

const NO_LINE_START = new Set(Array.from(',.;:!?)]}%’”»…·、。，．：；！？）］｝〉》」』】〕ー々ぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮ'));
const NO_LINE_END = new Set(Array.from('([{‘“«（［｛〈《「『【〔'));

/** Closing punctuation that must stay on the line of the preceding character. */
export function isNoLineStart(ch: string): boolean {
  return NO_LINE_START.has(ch);
}

/** Opening punctuation that must stay with the following character. */
export function isNoLineEnd(ch: string): boolean {
  return NO_LINE_END.has(ch);
}
