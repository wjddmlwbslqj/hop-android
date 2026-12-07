import { DEFAULT_PARA_FORMAT, type CharFormat, type LineSpacing, type ParaFormat } from '../model';
import { autoLineToPercent, halfPointsToPoints, twipsToHwp } from '../units';
import type { ParaProps } from './para-props';
import type { FontSlot, RunProps } from './run-props';
import type { ThemeFonts } from './theme';

/** OOXML's built-in size when nothing in the cascade sets `w:sz` (10pt). */
const DEFAULT_HALF_POINTS = 20;

export function resolveCharFormat(props: RunProps, theme: ThemeFonts): CharFormat {
  const lang = props.eastAsiaLang;
  return {
    fontLatin: resolveFont(props.ascii, theme, lang) ?? resolveFont(props.hAnsi, theme, lang),
    fontEastAsian: resolveFont(props.eastAsia, theme, lang),
    sizePt: halfPointsToPoints(props.sizeHalfPt ?? DEFAULT_HALF_POINTS),
    bold: props.bold ?? false,
    italic: props.italic ?? false,
    underline: props.underline ?? 'none',
    underlineColor: props.underlineColor ?? null,
    strike: props.strike ?? 'none',
    color: props.color ?? null,
    highlight: props.highlight ?? props.shading ?? null,
    verticalPosition: props.verticalPosition ?? 'baseline',
  };
}

function resolveFont(slot: FontSlot | undefined, theme: ThemeFonts, lang: string | undefined): string | null {
  if (!slot) return null;
  if (slot.theme) return theme.resolve(slot.theme, lang);
  return slot.name?.trim() || null;
}

export function resolveParaFormat(props: ParaProps): ParaFormat {
  return {
    align: props.align ?? DEFAULT_PARA_FORMAT.align,
    indentLeft: props.indentLeft ?? 0,
    indentRight: props.indentRight ?? 0,
    firstLine: props.firstLine ?? 0,
    spaceBefore: Math.max(0, props.spaceBefore ?? 0),
    spaceAfter: Math.max(0, props.spaceAfter ?? 0),
    lineSpacing: resolveLineSpacing(props.line),
    keepWithNext: props.keepWithNext ?? false,
    keepLines: props.keepLines ?? false,
    widowControl: props.widowControl ?? false,
    tabStops: props.tabs ?? [],
  };
}

function resolveLineSpacing(line: ParaProps['line']): LineSpacing {
  if (!line || line.value <= 0) return { kind: 'percent', percent: 100 };
  if (line.rule === 'exact') return { kind: 'exact', value: twipsToHwp(line.value) };
  if (line.rule === 'atLeast') return { kind: 'atLeast', value: twipsToHwp(line.value) };
  return { kind: 'percent', percent: autoLineToPercent(line.value) };
}
