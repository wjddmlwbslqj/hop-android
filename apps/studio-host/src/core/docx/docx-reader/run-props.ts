import type { Color, StrikeStyle, UnderlineStyle, VerticalPosition } from '../model';
import { attr, firstChild, type XmlElement } from '../xml';
import { hexColor, highlightColor, numberAttr, onOff, shadingFill, valAttr } from './ooxml-values';

/** One `w:rFonts` slot: explicit name or theme reference (theme wins inside one element). */
export interface FontSlot {
  name?: string;
  theme?: string;
}

/** Partial run properties as written at one level of the style cascade. */
export interface RunProps {
  ascii?: FontSlot;
  hAnsi?: FontSlot;
  eastAsia?: FontSlot;
  sizeHalfPt?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: UnderlineStyle;
  underlineColor?: Color | null;
  strike?: StrikeStyle;
  color?: Color | null;
  highlight?: Color | null;
  shading?: Color | null;
  verticalPosition?: VerticalPosition;
  hidden?: boolean;
  caps?: boolean;
  eastAsiaLang?: string;
}

const UNDERLINES: Record<string, UnderlineStyle> = {
  none: 'none', single: 'single', words: 'single', double: 'double', thick: 'thick',
  dotted: 'dotted', dottedHeavy: 'dotted', dash: 'dashed', dashedHeavy: 'dashed',
  dashLong: 'dashed', dashLongHeavy: 'dashed', dotDash: 'dashed', dashDotHeavy: 'dashed',
  dotDotDash: 'dashed', dashDotDotHeavy: 'dashed', wave: 'wave', wavyHeavy: 'wave', wavyDouble: 'wave',
};

export function parseRunProps(rPr: XmlElement | null): RunProps {
  const props: RunProps = {};
  if (!rPr) return props;
  readFonts(firstChild(rPr, 'w:rFonts'), props);
  const size = numberAttr(firstChild(rPr, 'w:sz'), 'w:val');
  if (size !== undefined && size > 0) props.sizeHalfPt = size;
  props.bold = onOff(firstChild(rPr, 'w:b'));
  props.italic = onOff(firstChild(rPr, 'w:i'));
  props.hidden = onOff(firstChild(rPr, 'w:vanish'));
  props.caps = onOff(firstChild(rPr, 'w:caps'));
  readUnderline(firstChild(rPr, 'w:u'), props);
  readStrike(rPr, props);
  const color = firstChild(rPr, 'w:color');
  if (color) props.color = hexColor(attr(color, 'w:val'));
  const highlight = firstChild(rPr, 'w:highlight');
  if (highlight) props.highlight = highlightColor(valAttr(highlight));
  const shading = shadingFill(firstChild(rPr, 'w:shd'));
  if (shading !== undefined) props.shading = shading;
  const vertAlign = valAttr(firstChild(rPr, 'w:vertAlign'));
  if (vertAlign) props.verticalPosition = toVerticalPosition(vertAlign);
  const lang = attr(firstChild(rPr, 'w:lang'), 'w:eastAsia');
  if (lang) props.eastAsiaLang = lang;
  return stripUndefined(props);
}

function readFonts(rFonts: XmlElement | null, props: RunProps): void {
  if (!rFonts) return;
  const slot = (nameKey: string, themeKey: string): FontSlot | undefined => {
    const theme = attr(rFonts, themeKey);
    const name = attr(rFonts, nameKey);
    if (theme) return { theme };
    if (name) return { name };
    return undefined;
  };
  props.ascii = slot('w:ascii', 'w:asciiTheme');
  props.hAnsi = slot('w:hAnsi', 'w:hAnsiTheme');
  props.eastAsia = slot('w:eastAsia', 'w:eastAsiaTheme');
}

function readUnderline(u: XmlElement | null, props: RunProps): void {
  if (!u) return;
  props.underline = UNDERLINES[valAttr(u) ?? 'single'] ?? 'single';
  const color = attr(u, 'w:color');
  if (color) props.underlineColor = hexColor(color);
}

function readStrike(rPr: XmlElement, props: RunProps): void {
  const single = onOff(firstChild(rPr, 'w:strike'));
  const double = onOff(firstChild(rPr, 'w:dstrike'));
  if (double) props.strike = 'double';
  else if (single) props.strike = 'single';
  else if (single === false || double === false) props.strike = 'none';
}

function toVerticalPosition(value: string): VerticalPosition {
  if (value === 'superscript') return 'superscript';
  if (value === 'subscript') return 'subscript';
  return 'baseline';
}

function stripUndefined<T extends object>(value: T): T {
  for (const key of Object.keys(value) as Array<keyof T>) {
    if (value[key] === undefined) delete value[key];
  }
  return value;
}

/** Applies `top` over `base` (later cascade level wins per property). */
export function mergeRunProps(base: RunProps, top: RunProps): RunProps {
  return { ...base, ...top };
}
