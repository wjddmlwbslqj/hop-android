import { DEFAULT_CHAR_FORMAT, type CharFormat, type Color, type UnderlineStyle } from '../model';
import { el, type XmlElement } from '../xml';

/** Word's 16 highlight colors; any other highlight becomes run shading. */
const HIGHLIGHT_NAMES: Record<string, string> = {
  '#000000': 'black', '#0000FF': 'blue', '#00FFFF': 'cyan', '#00FF00': 'green', '#FF00FF': 'magenta',
  '#FF0000': 'red', '#FFFF00': 'yellow', '#FFFFFF': 'white', '#000080': 'darkBlue', '#008080': 'darkCyan',
  '#008000': 'darkGreen', '#800080': 'darkMagenta', '#800000': 'darkRed', '#808000': 'darkYellow',
  '#808080': 'darkGray', '#C0C0C0': 'lightGray',
};

const UNDERLINES: Record<UnderlineStyle, string> = {
  none: 'none', single: 'single', double: 'double', thick: 'thick', dotted: 'dotted', dashed: 'dash', wave: 'wave',
};

/** Fallback when the model names no font for a script. */
export const FALLBACK_FONT = '맑은 고딕';

export function hexValue(color: Color | null): string {
  return color ? color.replace(/^#/, '').toUpperCase() : 'auto';
}

export function halfPoints(sizePt: number): number {
  return Math.max(2, Math.round(sizePt * 2));
}

function resolvedFonts(char: CharFormat): { latin: string; eastAsian: string } {
  const latin = char.fontLatin ?? char.fontEastAsian ?? FALLBACK_FONT;
  return { latin, eastAsian: char.fontEastAsian ?? latin };
}

const toggle = (name: string, on: boolean): XmlElement => (on ? el(name) : el(name, { 'w:val': 0 }));

/**
 * `w:rPr` children in CT_RPr order for the properties where `char` differs
 * from `base` (the document defaults). With `base = null` the fonts, size and
 * color are always written (used for `w:docDefaults`).
 */
export function runPropertyElements(char: CharFormat, base: CharFormat | null): XmlElement[] {
  const ref = base ?? DEFAULT_CHAR_FORMAT;
  const out: XmlElement[] = [];
  const fonts = resolvedFonts(char);
  const baseFonts = resolvedFonts(ref);
  if (!base || fonts.latin !== baseFonts.latin || fonts.eastAsian !== baseFonts.eastAsian) {
    out.push(el('w:rFonts', { 'w:ascii': fonts.latin, 'w:hAnsi': fonts.latin, 'w:eastAsia': fonts.eastAsian, 'w:cs': fonts.latin }));
  }
  if (char.bold !== ref.bold) out.push(toggle('w:b', char.bold), toggle('w:bCs', char.bold));
  if (char.italic !== ref.italic) out.push(toggle('w:i', char.italic), toggle('w:iCs', char.italic));
  if (char.strike !== ref.strike) {
    out.push(toggle('w:strike', char.strike === 'single'));
    if (char.strike === 'double' || ref.strike === 'double') out.push(toggle('w:dstrike', char.strike === 'double'));
  }
  if (!base || char.color !== ref.color) out.push(el('w:color', { 'w:val': hexValue(char.color) }));
  if (!base || halfPoints(char.sizePt) !== halfPoints(ref.sizePt)) {
    out.push(el('w:sz', { 'w:val': halfPoints(char.sizePt) }), el('w:szCs', { 'w:val': halfPoints(char.sizePt) }));
  }
  const highlightChanged = char.highlight !== ref.highlight;
  const highlightName = char.highlight ? HIGHLIGHT_NAMES[char.highlight] : 'none';
  if (highlightChanged && highlightName) out.push(el('w:highlight', { 'w:val': highlightName }));
  if (char.underline !== ref.underline || char.underlineColor !== ref.underlineColor) {
    const attrs: Record<string, string> = { 'w:val': UNDERLINES[char.underline] };
    if (char.underline !== 'none' && char.underlineColor) attrs['w:color'] = hexValue(char.underlineColor);
    out.push(el('w:u', attrs));
  }
  if (highlightChanged && !highlightName) {
    out.push(el('w:shd', { 'w:val': 'clear', 'w:color': 'auto', 'w:fill': hexValue(char.highlight) }));
  }
  if (char.verticalPosition !== ref.verticalPosition) out.push(el('w:vertAlign', { 'w:val': char.verticalPosition }));
  return out;
}

/** `w:rPr` element, or null when nothing differs from `base`. */
export function runProperties(char: CharFormat, base: CharFormat): XmlElement | null {
  const children = runPropertyElements(char, base);
  return children.length > 0 ? el('w:rPr', {}, children) : null;
}
