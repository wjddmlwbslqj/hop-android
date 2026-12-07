import type { CharFormat, ListDefinition, ListLevel, NumberFormat } from '../model';
import { el, type XmlElement } from '../xml';
import { WORD_PART_NAMESPACES } from './namespaces';
import { runProperties } from './run-props';

const NUMBER_FORMATS: Record<NumberFormat, string> = {
  decimal: 'decimal', decimalZero: 'decimalZero', upperRoman: 'upperRoman', lowerRoman: 'lowerRoman',
  upperLetter: 'upperLetter', lowerLetter: 'lowerLetter', circledDecimal: 'decimalEnclosedCircle',
  ganada: 'ganada', chosung: 'chosung', hanjaNumber: 'ideographDigital', koreanCounting: 'koreanCounting',
  bullet: 'bullet', none: 'none',
};

const MAX_LEVELS = 9;

export interface NumberingResult {
  /** `word/numbering.xml` root, or null when the document has no lists. */
  root: XmlElement | null;
  /** Model list id -> `w:numId` (1-based). */
  numIds: Map<string, number>;
}

/** One abstract definition plus one instance per model list, in that schema order. */
export function buildNumbering(lists: ListDefinition[], baseChar: CharFormat): NumberingResult {
  const numIds = new Map<string, number>();
  const usable = lists.filter((list) => list.levels.length > 0);
  if (usable.length === 0) return { root: null, numIds };
  const abstracts = usable.map((list, index) => el('w:abstractNum', { 'w:abstractNumId': index }, [
    el('w:multiLevelType', { 'w:val': 'multilevel' }),
    ...list.levels.slice(0, MAX_LEVELS).map((level, levelIndex) => levelElement(level, levelIndex, baseChar)),
  ]));
  const nums = usable.map((list, index) => {
    numIds.set(list.id, index + 1);
    return el('w:num', { 'w:numId': index + 1 }, [el('w:abstractNumId', { 'w:val': index })]);
  });
  return { root: el('w:numbering', { ...WORD_PART_NAMESPACES }, [...abstracts, ...nums]), numIds };
}

/** CT_Lvl order: start, numFmt, suff, lvlText, lvlJc, rPr. */
function levelElement(level: ListLevel, index: number, baseChar: CharFormat): XmlElement {
  const bullet = level.kind === 'bullet' || level.format === 'bullet';
  const children: XmlElement[] = [
    el('w:start', { 'w:val': Math.max(0, level.start) }),
    el('w:numFmt', { 'w:val': bullet ? 'bullet' : NUMBER_FORMATS[level.format] }),
    // HWP puts the label right before the text; a space suffix is the closest Word equivalent.
    el('w:suff', { 'w:val': 'space' }),
    el('w:lvlText', { 'w:val': bullet ? (level.template || '•') : levelText(level) }),
    el('w:lvlJc', { 'w:val': 'left' }),
  ];
  const rPr = level.labelChar ? runProperties({ ...baseChar, ...level.labelChar }, baseChar) : null;
  if (rPr) children.push(rPr);
  return el('w:lvl', { 'w:ilvl': index }, children);
}

/** A level without numbers keeps only its literal label text. */
function levelText(level: ListLevel): string {
  if (level.format === 'none') return level.template.replace(/%[1-9]/g, '');
  return level.template;
}
