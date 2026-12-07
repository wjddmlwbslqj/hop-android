import type { ListDefinition, ListLevel, NumberFormat } from '../model';
import { attr, childElements, firstChild, textContent, type XmlElement } from '../xml';
import { intAttr } from './values';

/** Word supports 9 list levels; HWPX numberings carry 10. */
const MAX_LEVELS = 9;

const NUMBER_FORMATS: Record<string, NumberFormat> = {
  DIGIT: 'decimal', CIRCLED_DIGIT: 'circledDecimal', ROMAN_CAPITAL: 'upperRoman', ROMAN_SMALL: 'lowerRoman',
  LATIN_CAPITAL: 'upperLetter', LATIN_SMALL: 'lowerLetter', CIRCLED_LATIN_CAPITAL: 'upperLetter',
  CIRCLED_LATIN_SMALL: 'lowerLetter', HANGUL_SYLLABLE: 'ganada', CIRCLED_HANGUL_SYLLABLE: 'ganada',
  HANGUL_JAMO: 'chosung', CIRCLED_HANGUL_JAMO: 'chosung', HANGUL_PHONETIC: 'koreanCounting',
  IDEOGRAPH: 'hanjaNumber', CIRCLED_IDEOGRAPH: 'hanjaNumber',
};

/** `hh:numberings` / `hh:bullets` turned into model list definitions on demand. */
export class ListShapes {
  private readonly numberings = new Map<number, XmlElement>();
  private readonly bullets = new Map<number, string>();

  constructor(refList: XmlElement | null) {
    const numberings = firstChild(refList, 'hh:numberings');
    for (const numbering of numberings ? childElements(numberings, 'hh:numbering') : []) {
      this.numberings.set(intAttr(numbering, 'id', -1), numbering);
    }
    const bullets = firstChild(refList, 'hh:bullets');
    for (const bullet of bullets ? childElements(bullets, 'hh:bullet') : []) {
      this.bullets.set(intAttr(bullet, 'id', -1), bulletChar(bullet));
    }
  }

  /** `prefix` separates outline numbering (section outline shape) from paragraph numbering. */
  numbering(id: number, prefix: 'number' | 'outline'): ListDefinition | null {
    const numbering = this.numberings.get(id);
    if (!numbering) return null;
    const heads = new Map<number, XmlElement>();
    for (const head of childElements(numbering, 'hh:paraHead')) heads.set(intAttr(head, 'level', 0), head);
    const levels: ListLevel[] = [];
    for (let level = 1; level <= MAX_LEVELS; level += 1) levels.push(numberLevel(heads.get(level) ?? null));
    return { id: `${prefix}:${id}`, levels };
  }

  bullet(id: number): ListDefinition | null {
    const char = this.bullets.get(id);
    if (char === undefined) return null;
    const level: ListLevel = { kind: 'bullet', format: 'bullet', template: char, start: 1, labelChar: null };
    return { id: `bullet:${id}`, levels: Array.from({ length: MAX_LEVELS }, () => ({ ...level })) };
  }
}

function numberLevel(head: XmlElement | null): ListLevel {
  const raw = head ? textContent(head) : '';
  // HWPX writes level references as ^1..^10; Word uses %1..%9.
  const template = raw.replace(/\^(10|[1-9])/g, (_match, digits: string) => (digits === '10' ? '' : `%${digits}`));
  return {
    kind: 'number',
    format: NUMBER_FORMATS[attr(head, 'numFormat') ?? 'DIGIT'] ?? 'decimal',
    template,
    start: Math.max(0, intAttr(head, 'start', 1)),
    labelChar: null,
  };
}

/** Image bullets and private-use symbol-font characters fall back to a plain bullet. */
function bulletChar(bullet: XmlElement): string {
  const char = [...(attr(bullet, 'char') ?? '')][0];
  if (!char || attr(bullet, 'useImage') === '1') return '•';
  const code = char.codePointAt(0) ?? 0;
  return code >= 0xe000 && code <= 0xf8ff ? '•' : char;
}
