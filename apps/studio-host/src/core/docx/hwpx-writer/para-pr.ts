import type { Alignment, LineSpacing, ParaFormat } from '../model';
import { el, type XmlElement } from '../xml';

export interface ParaHeading {
  type: 'NONE' | 'NUMBER' | 'BULLET' | 'OUTLINE';
  idRef: number;
  level: number;
}

export interface ParaPrSpec {
  format: ParaFormat;
  heading: ParaHeading;
  tabPrId: number;
}

const HWPUNITCHAR_NS = 'http://www.hancom.co.kr/hwpml/2016/HwpUnitChar';

const ALIGN: Record<Alignment, string> = {
  left: 'LEFT', center: 'CENTER', right: 'RIGHT', justify: 'JUSTIFY', distribute: 'DISTRIBUTE',
};

/**
 * HWP hanging indents apply from the second line on, while the model (like
 * OOXML) keeps `indentLeft` for the body lines and pulls the first line
 * out. Convert to HWP's margin/indent pair.
 */
export function hwpParagraphIndents(format: ParaFormat): { left: number; indent: number } {
  if (format.firstLine >= 0) return { left: format.indentLeft, indent: format.firstLine };
  return { left: format.indentLeft + format.firstLine, indent: format.firstLine };
}

function marginBlock(format: ParaFormat, scale: 1 | 2): XmlElement {
  const { left, indent } = hwpParagraphIndents(format);
  const value = (amount: number): Record<string, string | number> => ({ value: Math.round(amount) * scale, unit: 'HWPUNIT' });
  return el('hh:margin', {}, [
    el('hc:intent', value(indent)),
    el('hc:left', value(left)),
    el('hc:right', value(format.indentRight)),
    el('hc:prev', value(format.spaceBefore)),
    el('hc:next', value(format.spaceAfter)),
  ]);
}

function lineSpacingBlock(spacing: LineSpacing, scale: 1 | 2): XmlElement {
  if (spacing.kind === 'percent') {
    return el('hh:lineSpacing', { type: 'PERCENT', value: Math.max(1, Math.round(spacing.percent)), unit: 'HWPUNIT' });
  }
  const type = spacing.kind === 'exact' ? 'FIXED' : 'AT_LEAST';
  return el('hh:lineSpacing', { type, value: Math.max(1, Math.round(spacing.value)) * scale, unit: 'HWPUNIT' });
}

/**
 * Builds `<hh:paraPr>`. Lengths are written like the engine does: the
 * HwpUnitChar case carries physical HWPUNIT and the default branch the
 * doubled internal value. Page breaks are paragraph attributes
 * (`hp:p@pageBreak`), so `pageBreakBefore` stays off here.
 */
export function buildParaPr(id: number, spec: ParaPrSpec): XmlElement {
  const { format, heading } = spec;
  const flag = (value: boolean): number => (value ? 1 : 0);
  return el('hh:paraPr', {
    id, tabPrIDRef: spec.tabPrId, condense: 0, fontLineHeight: 0, snapToGrid: 1, suppressLineNumbers: 0, checked: 0,
  }, [
    el('hh:align', { horizontal: ALIGN[format.align], vertical: 'BASELINE' }),
    el('hh:heading', { type: heading.type, idRef: heading.idRef, level: heading.level }),
    el('hh:breakSetting', {
      breakLatinWord: 'KEEP_WORD',
      breakNonLatinWord: 'KEEP_WORD',
      widowOrphan: flag(format.widowControl),
      keepWithNext: flag(format.keepWithNext),
      keepLines: flag(format.keepLines),
      pageBreakBefore: 0,
      lineWrap: 'BREAK',
    }),
    el('hh:autoSpacing', { eAsianEng: 0, eAsianNum: 0 }),
    el('hp:switch', {}, [
      el('hp:case', { 'hp:required-namespace': HWPUNITCHAR_NS }, [marginBlock(format, 1), lineSpacingBlock(format.lineSpacing, 1)]),
      el('hp:default', {}, [marginBlock(format, 2), lineSpacingBlock(format.lineSpacing, 2)]),
    ]),
    el('hh:border', {
      borderFillIDRef: 2, offsetLeft: 0, offsetRight: 0, offsetTop: 0, offsetBottom: 0, connect: 0, ignoreMargin: 0,
    }),
  ]);
}
