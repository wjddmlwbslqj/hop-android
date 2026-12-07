import type { ListDefinition, ListLevel, NumberFormat, TabStop } from '../model';
import { el, type XmlElement } from '../xml';

const HWPUNITCHAR_NS = 'http://www.hancom.co.kr/hwpml/2016/HwpUnitChar';
/** "Use the paragraph's own character shape" for list labels. */
const PARAGRAPH_CHAR_SHAPE = 4294967295;
const HWPX_LEVELS = 10;

const NUM_FORMATS: Record<NumberFormat, string> = {
  decimal: 'DIGIT', decimalZero: 'DIGIT', upperRoman: 'ROMAN_CAPITAL', lowerRoman: 'ROMAN_SMALL',
  upperLetter: 'LATIN_CAPITAL', lowerLetter: 'LATIN_SMALL', circledDecimal: 'CIRCLED_DIGIT',
  ganada: 'HANGUL_SYLLABLE', chosung: 'HANGUL_JAMO', hanjaNumber: 'IDEOGRAPH',
  koreanCounting: 'HANGUL_PHONETIC', bullet: 'DIGIT', none: 'DIGIT',
};

/** Converts a Word label template ('%1.%2)') into HWPX paraHead text ('^1.^2)'). */
export function hwpxLabelTemplate(levels: ListLevel[], levelIndex: number): string {
  const level = levels[levelIndex];
  if (!level || level.kind === 'bullet') return '';
  return level.template.replace(/%([1-9])/g, (_match, digit: string) => {
    const referenced = levels[Number(digit) - 1];
    return referenced && referenced.format !== 'none' ? `^${digit}` : '';
  });
}

function paraHead(levels: ListLevel[], index: number): XmlElement {
  const level = levels[index] ?? levels[levels.length - 1];
  const text = level ? hwpxLabelTemplate(levels, Math.min(index, levels.length - 1)) : '';
  const attrs = {
    start: Math.max(0, level?.start ?? 1),
    level: index + 1,
    align: 'LEFT',
    useInstWidth: 0,
    autoIndent: 0,
    widthAdjust: 0,
    textOffsetType: 'PERCENT',
    textOffset: 50,
    numFormat: NUM_FORMATS[level?.format ?? 'decimal'],
    charPrIDRef: PARAGRAPH_CHAR_SHAPE,
    checkable: 0,
  };
  return text ? el('hh:paraHead', attrs, [text]) : el('hh:paraHead', attrs);
}

/** `<hh:numbering>` with 10 level heads (HWPX ids are 1-based). */
export function buildNumbering(id: number, list: ListDefinition): XmlElement {
  const heads: XmlElement[] = [];
  for (let index = 0; index < HWPX_LEVELS; index += 1) heads.push(paraHead(list.levels, index));
  return el('hh:numbering', { id, start: 0 }, heads);
}

/** `<hh:bullet>` for one bullet character. */
export function buildBullet(id: number, char: string): XmlElement {
  return el('hh:bullet', { id, char, useImage: 0 }, [
    el('hh:paraHead', {
      level: 0, align: 'LEFT', useInstWidth: 0, autoIndent: 0, widthAdjust: 0, textOffsetType: 'PERCENT',
      textOffset: 50, numFormat: 'DIGIT', charPrIDRef: PARAGRAPH_CHAR_SHAPE, checkable: 0,
    }),
  ]);
}

const TAB_TYPES: Record<TabStop['kind'], string> = { left: 'LEFT', right: 'RIGHT', center: 'CENTER', decimal: 'DECIMAL' };
const TAB_LEADERS: Record<TabStop['leader'], string> = { none: 'NONE', dot: 'DOT', hyphen: 'DASH', underscore: 'SOLID' };

/** `<hh:tabPr>` with explicit stops; positions follow the paraPr case/default scaling. */
export function buildTabPr(id: number, stops: TabStop[]): XmlElement {
  const items = stops.map((stop) => el('hp:switch', {}, [
    el('hp:case', { 'hp:required-namespace': HWPUNITCHAR_NS }, [
      el('hh:tabItem', { pos: stop.position, type: TAB_TYPES[stop.kind], leader: TAB_LEADERS[stop.leader], unit: 'HWPUNIT' }),
    ]),
    el('hp:default', {}, [
      el('hh:tabItem', { pos: stop.position * 2, type: TAB_TYPES[stop.kind], leader: TAB_LEADERS[stop.leader] }),
    ]),
  ]));
  return el('hh:tabPr', { id, autoTabLeft: 0, autoTabRight: 0 }, items);
}
