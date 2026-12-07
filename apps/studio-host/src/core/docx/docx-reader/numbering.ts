import type { ListDefinition, ListLevel, NumberFormat } from '../model';
import { attr, childElements, firstChild, type XmlElement } from '../xml';
import { numberAttr, normalizeSymbolChar, valAttr } from './ooxml-values';
import { parseParagraphProps, type ParaProps } from './para-props';
import { parseRunProps, type RunProps } from './run-props';

export interface NumberingLevel {
  level: ListLevel;
  para: ParaProps;
  run: RunProps;
}

const FORMATS: Record<string, NumberFormat> = {
  decimal: 'decimal', decimalZero: 'decimalZero', upperRoman: 'upperRoman', lowerRoman: 'lowerRoman',
  upperLetter: 'upperLetter', lowerLetter: 'lowerLetter', bullet: 'bullet', none: 'none',
  ganada: 'ganada', chosung: 'chosung', decimalEnclosedCircle: 'circledDecimal',
  decimalEnclosedCircleChinese: 'circledDecimal', koreanCounting: 'koreanCounting',
  koreanDigital: 'koreanCounting', koreanDigital2: 'hanjaNumber', koreanLegal: 'koreanCounting',
  ideographDigital: 'hanjaNumber', chineseCounting: 'hanjaNumber', japaneseCounting: 'hanjaNumber',
};

const MAX_LEVELS = 9;

/** `word/numbering.xml`: abstract list definitions and their concrete instances (w:num). */
export class NumberingDefinitions {
  private readonly abstracts = new Map<string, XmlElement>();
  private readonly nums = new Map<string, XmlElement>();
  private readonly levelCache = new Map<string, NumberingLevel[]>();

  constructor(root: XmlElement | null, private readonly styleNumId: (styleId: string) => string | undefined) {
    for (const node of root ? childElements(root, 'w:abstractNum') : []) {
      const id = attr(node, 'w:abstractNumId');
      if (id !== undefined) this.abstracts.set(id, node);
    }
    for (const node of root ? childElements(root, 'w:num') : []) {
      const id = attr(node, 'w:numId');
      if (id !== undefined) this.nums.set(id, node);
    }
  }

  has(numId: string): boolean {
    return this.levels(numId).length > 0;
  }

  level(numId: string, level: number): NumberingLevel | null {
    const levels = this.levels(numId);
    return levels[Math.min(level, levels.length - 1)] ?? null;
  }

  definition(numId: string): ListDefinition {
    return { id: numId, levels: this.levels(numId).map((entry) => entry.level) };
  }

  private levels(numId: string): NumberingLevel[] {
    const cached = this.levelCache.get(numId);
    if (cached) return cached;
    const num = this.nums.get(numId);
    const abstract = num ? this.resolveAbstract(valAttr(firstChild(num, 'w:abstractNumId')), 0) : null;
    const levels: NumberingLevel[] = [];
    for (let index = 0; abstract && index < MAX_LEVELS; index += 1) {
      const lvl = findLevel(abstract, index);
      const override = num ? findOverride(num, index) : null;
      const effective = override?.lvl ?? lvl;
      if (!effective) break;
      const parsed = readLevel(effective);
      if (override?.start !== undefined) parsed.level.start = override.start;
      levels.push(parsed);
    }
    this.levelCache.set(numId, levels);
    return levels;
  }

  /** Follows `w:numStyleLink` (list styles) to the abstract definition that holds the levels. */
  private resolveAbstract(abstractId: string | undefined, depth: number): XmlElement | null {
    const abstract = abstractId === undefined ? undefined : this.abstracts.get(abstractId);
    if (!abstract || depth > 4) return abstract ?? null;
    const link = valAttr(firstChild(abstract, 'w:numStyleLink'));
    if (!link) return abstract;
    const linkedNum = this.styleNumId(link);
    const linked = linkedNum ? this.nums.get(linkedNum) : undefined;
    const target = linked ? this.resolveAbstract(valAttr(firstChild(linked, 'w:abstractNumId')), depth + 1) : null;
    return target ?? abstract;
  }
}

function findLevel(abstract: XmlElement, index: number): XmlElement | null {
  return childElements(abstract, 'w:lvl').find((lvl) => Number(attr(lvl, 'w:ilvl') ?? 0) === index) ?? null;
}

function findOverride(num: XmlElement, index: number): { lvl: XmlElement | null; start?: number } | null {
  const override = childElements(num, 'w:lvlOverride').find((node) => Number(attr(node, 'w:ilvl') ?? -1) === index);
  if (!override) return null;
  return { lvl: firstChild(override, 'w:lvl'), start: numberAttr(firstChild(override, 'w:startOverride'), 'w:val') };
}

function readLevel(lvl: XmlElement): NumberingLevel {
  const formatName = valAttr(firstChild(lvl, 'w:numFmt')) ?? 'decimal';
  const format = FORMATS[formatName] ?? 'decimal';
  const run = parseRunProps(firstChild(lvl, 'w:rPr'));
  const rawText = valAttr(firstChild(lvl, 'w:lvlText')) ?? '';
  const font = run.ascii?.name ?? run.hAnsi?.name;
  const template = format === 'bullet' ? normalizeBullet(rawText, font) : rawText;
  return {
    level: {
      kind: format === 'bullet' ? 'bullet' : 'number',
      format,
      template,
      start: numberAttr(firstChild(lvl, 'w:start'), 'w:val') ?? 1,
      labelChar: null,
    },
    para: parseParagraphProps(firstChild(lvl, 'w:pPr')),
    run,
  };
}

function normalizeBullet(text: string, font: string | undefined): string {
  const first = [...text][0];
  if (!first) return '•';
  if (first === 'o') return '○';
  return normalizeSymbolChar(first, font);
}
