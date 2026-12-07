import type { CharFormat, UnderlineStyle } from '../model';
import { el, type XmlElement } from '../xml';
import { pointsToCharHeight } from '../units';

export interface FontIds {
  latin: number;
  eastAsian: number;
}

const LANG_KEYS = ['hangul', 'latin', 'hanja', 'japanese', 'other', 'symbol', 'user'] as const;

const UNDERLINE_SHAPES: Record<Exclude<UnderlineStyle, 'none'>, string> = {
  single: 'SOLID', double: 'DOUBLE_SLIM', thick: 'SOLID', dotted: 'DOT', dashed: 'DASH', wave: 'WAVE',
};

/** The charPr "border/fill" reference used by every engine-written charPr (no fill). */
const CHAR_BORDER_FILL_ID = 2;

function perLanguage(value: (lang: (typeof LANG_KEYS)[number]) => number): Record<string, number> {
  const attrs: Record<string, number> = {};
  for (const lang of LANG_KEYS) attrs[lang] = value(lang);
  return attrs;
}

/** Builds `<hh:charPr>` in the element order the engine's own serializer uses. */
export function buildCharPr(id: number, format: CharFormat, fonts: FontIds): XmlElement {
  const color = format.color ?? '#000000';
  const children: XmlElement[] = [
    el('hh:fontRef', perLanguage((lang) => (['hangul', 'hanja', 'japanese'].includes(lang) ? fonts.eastAsian : fonts.latin))),
    el('hh:ratio', perLanguage(() => 100)),
    el('hh:spacing', perLanguage(() => 0)),
    el('hh:relSz', perLanguage(() => 100)),
    el('hh:offset', perLanguage(() => 0)),
  ];
  if (format.italic) children.push(el('hh:italic'));
  if (format.bold) children.push(el('hh:bold'));
  children.push(
    el('hh:underline', {
      type: format.underline === 'none' ? 'NONE' : 'BOTTOM',
      shape: format.underline === 'none' ? 'SOLID' : UNDERLINE_SHAPES[format.underline],
      color: format.underlineColor ?? color,
    }),
    el('hh:strikeout', {
      shape: format.strike === 'none' ? 'NONE' : format.strike === 'double' ? 'DOUBLE_SLIM' : 'SOLID',
      color,
    }),
    el('hh:outline', { type: 'NONE' }),
    el('hh:shadow', { type: 'NONE', color: '#B2B2B2', offsetX: 10, offsetY: 10 }),
  );
  if (format.verticalPosition === 'superscript') children.push(el('hh:supscript'));
  if (format.verticalPosition === 'subscript') children.push(el('hh:subscript'));
  return el('hh:charPr', {
    id,
    height: pointsToCharHeight(format.sizePt),
    textColor: color,
    shadeColor: format.highlight ?? 'none',
    useFontSpace: 0,
    useKerning: 0,
    symMark: 'NONE',
    borderFillIDRef: CHAR_BORDER_FILL_ID,
  }, children);
}
