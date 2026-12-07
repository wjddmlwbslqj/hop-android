import { DEFAULT_CHAR_FORMAT, type CharFormat, type StrikeStyle, type UnderlineStyle } from '../model';
import { attr, childElements, firstChild, type XmlElement } from '../xml';
import { hwpxColor, intAttr } from './values';

type FontTables = Map<string, Map<number, string>>;

const UNDERLINE_SHAPES: Record<string, UnderlineStyle> = {
  SOLID: 'single', DOUBLE_SLIM: 'double', SLIM_THICK: 'double', THICK_SLIM: 'double', SLIM_THICK_SLIM: 'double',
  DASH: 'dashed', LONG_DASH: 'dashed', DASH_DOT: 'dashed', DASH_DOT_DOT: 'dashed',
  DOT: 'dotted', CIRCLE: 'dotted', WAVE: 'wave', DOUBLE_WAVE: 'wave',
};

const DOUBLE_LINES = new Set(['DOUBLE_SLIM', 'SLIM_THICK', 'THICK_SLIM', 'SLIM_THICK_SLIM', 'DOUBLE_WAVE']);

/** `hh:fontfaces` + `hh:charProperties` resolved into model character formats. */
export class CharShapes {
  private readonly formats = new Map<number, CharFormat>();

  constructor(refList: XmlElement | null) {
    const fonts = readFontFaces(firstChild(refList, 'hh:fontfaces'));
    const container = firstChild(refList, 'hh:charProperties');
    for (const charPr of container ? childElements(container, 'hh:charPr') : []) {
      this.formats.set(intAttr(charPr, 'id', -1), readCharPr(charPr, fonts));
    }
  }

  get(id: string | undefined): CharFormat {
    const format = this.formats.get(Number.parseInt(id ?? '', 10));
    return format ? { ...format } : { ...DEFAULT_CHAR_FORMAT };
  }
}

function readFontFaces(fontfaces: XmlElement | null): FontTables {
  const tables: FontTables = new Map();
  for (const face of fontfaces ? childElements(fontfaces, 'hh:fontface') : []) {
    const names = new Map<number, string>();
    for (const font of childElements(face, 'hh:font')) {
      const name = attr(font, 'face')?.trim();
      if (name) names.set(intAttr(font, 'id', -1), name);
    }
    tables.set((attr(face, 'lang') ?? '').toUpperCase(), names);
  }
  return tables;
}

function readCharPr(charPr: XmlElement, fonts: FontTables): CharFormat {
  const fontRef = firstChild(charPr, 'hh:fontRef');
  const font = (lang: string, key: string): string | null => fonts.get(lang)?.get(intAttr(fontRef, key, 0)) ?? null;
  const color = hwpxColor(attr(charPr, 'textColor')) ?? '#000000';
  const shade = hwpxColor(attr(charPr, 'shadeColor'));
  const underline = readUnderline(firstChild(charPr, 'hh:underline'));
  return {
    fontLatin: font('LATIN', 'latin'),
    fontEastAsian: font('HANGUL', 'hangul'),
    sizePt: Math.max(1, intAttr(charPr, 'height', 1000)) / 100,
    bold: firstChild(charPr, 'hh:bold') !== null,
    italic: firstChild(charPr, 'hh:italic') !== null,
    underline: underline.style,
    underlineColor: underline.color && underline.color !== color ? underline.color : null,
    strike: underline.strikeThrough ? 'single' : readStrike(firstChild(charPr, 'hh:strikeout')),
    color,
    highlight: shade === '#FFFFFF' ? null : shade,
    verticalPosition: verticalPosition(charPr),
  };
}

/** `type` BOTTOM = underline, CENTER = a line through the text, TOP = overline (no Word equivalent). */
function readUnderline(underline: XmlElement | null): { style: UnderlineStyle; color: string | null; strikeThrough: boolean } {
  const type = attr(underline, 'type') ?? 'NONE';
  const style = UNDERLINE_SHAPES[attr(underline, 'shape') ?? 'SOLID'] ?? 'single';
  return {
    style: type === 'BOTTOM' ? style : 'none',
    color: type === 'BOTTOM' ? hwpxColor(attr(underline, 'color')) : null,
    strikeThrough: type === 'CENTER',
  };
}

/** Only real line shapes strike through ("NONE"/"3D" are placeholders), as in the engine's parser. */
function readStrike(strikeout: XmlElement | null): StrikeStyle {
  const shape = attr(strikeout, 'shape') ?? 'NONE';
  if (!(shape in UNDERLINE_SHAPES)) return 'none';
  return DOUBLE_LINES.has(shape) ? 'double' : 'single';
}

function verticalPosition(charPr: XmlElement): CharFormat['verticalPosition'] {
  if (firstChild(charPr, 'hh:supscript') || firstChild(charPr, 'hh:superscript')) return 'superscript';
  if (firstChild(charPr, 'hh:subscript')) return 'subscript';
  return 'baseline';
}
