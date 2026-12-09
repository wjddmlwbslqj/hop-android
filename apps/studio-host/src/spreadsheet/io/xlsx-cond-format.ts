import { childElements, escapeXml, firstChild, parseXml, textContent, type XmlElement } from '../../core/docx/xml';
import { formatCellRef, formatRangeRef, parseRangeRef, type RangeCoord } from '../engine/cell-ref';
import type { ConditionalRule } from '../engine/workbook-model';
import { toArgb, type StyleBook } from './xlsx-styles-write';

/**
 * Conditional formatting <-> `<conditionalFormatting>` / `<cfRule>` (+ `dxfs` in styles.xml).
 * The model offers colour scales, data bars, greater / less / equal, contains-text and duplicate values; every
 * other rule type of a foreign file is counted so the open notice can say what was not kept.
 */

const DEFAULT_SCALE = { min: '#FCA5A5', mid: '#FEF08A', max: '#86EFAC' };
const DEFAULT_BAR = '#2563EB';
const OPERATORS = { gt: 'greaterThan', lt: 'lessThan', eq: 'equal' } as const;

// ---------------------------------------------------------------------------------------------- write

/** `#rrggbb`, `rrggbb`, `rgb(r,g,b)` / `rgba(r,g,b,a)` (alpha dropped) -> `AARRGGBB`; null for anything else. */
function cssToArgb(value: string | undefined, fallback: string): string {
  const direct = toArgb(value);
  if (direct) return direct;
  const rgb = /^rgba?\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})/i.exec(value ?? '');
  if (rgb) return `FF${[rgb[1], rgb[2], rgb[3]].map((n) => Math.min(255, Number(n)).toString(16).padStart(2, '0')).join('').toUpperCase()}`;
  return toArgb(fallback) ?? 'FF000000';
}

function quoteOperand(operand: string): string {
  const trimmed = operand.trim();
  return trimmed !== '' && Number.isFinite(Number(trimmed)) ? String(Number(trimmed)) : `"${operand.replace(/"/g, '""')}"`;
}

function cfRuleXml(rule: ConditionalRule, priority: number, styles: StyleBook): string {
  switch (rule.kind) {
    case 'colorScale': {
      const colors = [rule.minColor ?? DEFAULT_SCALE.min, rule.midColor ?? DEFAULT_SCALE.mid, rule.maxColor ?? DEFAULT_SCALE.max];
      return (
        `<cfRule type="colorScale" priority="${priority}"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/>` +
        `${colors.map((c) => `<color rgb="${cssToArgb(c, DEFAULT_SCALE.mid)}"/>`).join('')}</colorScale></cfRule>`
      );
    }
    case 'dataBar':
      return (
        `<cfRule type="dataBar" priority="${priority}"><dataBar><cfvo type="min"/><cfvo type="max"/>` +
        `<color rgb="${cssToArgb(rule.barColor, DEFAULT_BAR)}"/></dataBar></cfRule>`
      );
    case 'gt':
    case 'lt':
    case 'eq':
      return (
        `<cfRule type="cellIs" dxfId="${styles.dxfId(rule.bg, rule.color)}" priority="${priority}" operator="${OPERATORS[rule.kind]}">` +
        `<formula>${quoteOperand(rule.operand)}</formula></cfRule>`
      );
    case 'contains': {
      const first = formatCellRef(rule.range.startRow, rule.range.startCol);
      const quoted = escapeXml(rule.operand.replace(/"/g, '""'));
      return (
        `<cfRule type="containsText" dxfId="${styles.dxfId(rule.bg, rule.color)}" priority="${priority}" operator="containsText" text="${escapeXml(rule.operand)}">` +
        `<formula>NOT(ISERROR(SEARCH("${quoted}",${first})))</formula></cfRule>`
      );
    }
    case 'duplicate':
      return `<cfRule type="duplicateValues" dxfId="${styles.dxfId(rule.bg, rule.color)}" priority="${priority}"/>`;
  }
}

/** `<conditionalFormatting>` blocks of one sheet (one block per rule, priorities 1..n in model order). */
export function buildConditionalFormattingXml(rules: readonly ConditionalRule[], styles: StyleBook): string {
  return rules
    .map((rule, index) => {
      const { range } = rule;
      const sqref = formatRangeRef(range.startRow, range.startCol, range.endRow, range.endCol);
      return `<conditionalFormatting sqref="${sqref}">${cfRuleXml(rule, index + 1, styles)}</conditionalFormatting>`;
    })
    .join('');
}

// ----------------------------------------------------------------------------------------------- read

export interface Dxf {
  bg?: string;
  color?: string;
}

function rgbOf(el: XmlElement | null): string | undefined {
  const rgb = el?.attrs.rgb?.trim().replace(/^#/, '');
  if (!rgb || !/^(?:[0-9a-fA-F]{6}|[0-9a-fA-F]{8})$/.test(rgb)) return undefined;
  return `#${rgb.slice(-6).toUpperCase()}`;
}

/** `<dxfs>` of styles.xml: fill colour (`bgColor` of a solid pattern, else `fgColor`) and font colour per entry. */
export function readDxfs(stylesXml: string | undefined): Dxf[] {
  if (!stylesXml) return [];
  const root = parseXml(stylesXml);
  return childElements(firstChild(root, 'dxfs'), 'dxf').map((dxf) => {
    const pattern = firstChild(firstChild(dxf, 'fill'), 'patternFill');
    const bg = rgbOf(firstChild(pattern, 'bgColor')) ?? rgbOf(firstChild(pattern, 'fgColor'));
    const color = rgbOf(firstChild(firstChild(dxf, 'font'), 'color'));
    return { ...(bg ? { bg } : {}), ...(color ? { color } : {}) };
  });
}

interface ReadResult {
  rules: ConditionalRule[];
  /** cfRules of a type the model cannot represent */
  unsupported: number;
}

function ranges(sqref: string | undefined): RangeCoord[] {
  return (sqref ?? '')
    .split(/\s+/)
    .map((part) => parseRangeRef(part))
    .filter((range): range is RangeCoord => range !== null);
}

function operandText(formula: XmlElement | null): string | null {
  const text = textContent(formula).trim();
  if (/^-?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(text)) return text;
  const quoted = /^"((?:[^"]|"")*)"$/.exec(text);
  return quoted ? quoted[1].replace(/""/g, '"') : null;
}

function mixHex(a: string, b: string): string {
  const channel = (i: number) => Math.round((parseInt(a.slice(i, i + 2), 16) + parseInt(b.slice(i, i + 2), 16)) / 2).toString(16).padStart(2, '0');
  return `#${channel(1)}${channel(3)}${channel(5)}`.toUpperCase();
}

function colorScaleRule(rule: XmlElement, id: string, range: RangeCoord): ConditionalRule | null {
  const scale = firstChild(rule, 'colorScale');
  const colors = childElements(scale, 'color').map(rgbOf);
  if (colors.length < 2 || colors.some((c) => c === undefined)) return null;
  const [minColor, midOrMax, maxColor] = colors as string[];
  // A two colour scale is drawn like a three colour scale whose middle is the blend of the ends.
  return colors.length === 2
    ? { id, kind: 'colorScale', range, minColor, midColor: mixHex(minColor, midOrMax), maxColor: midOrMax }
    : { id, kind: 'colorScale', range, minColor, midColor: midOrMax, maxColor };
}

function ruleFor(rule: XmlElement, id: string, range: RangeCoord, dxfs: readonly Dxf[]): ConditionalRule | null {
  const dxf = dxfs[Number(rule.attrs.dxfId)] ?? {};
  const style = { bg: dxf.bg ?? '#FFC7CE', color: dxf.color ?? '#9C0006' };
  switch (rule.attrs.type) {
    case 'colorScale':
      return colorScaleRule(rule, id, range);
    case 'dataBar': {
      const barColor = rgbOf(firstChild(firstChild(rule, 'dataBar'), 'color'));
      return { id, kind: 'dataBar', range, ...(barColor ? { barColor } : {}) };
    }
    case 'duplicateValues':
      return { id, kind: 'duplicate', range, ...style };
    case 'cellIs': {
      const kind = (Object.keys(OPERATORS) as Array<keyof typeof OPERATORS>).find((k) => OPERATORS[k] === rule.attrs.operator);
      const operand = operandText(firstChild(rule, 'formula'));
      return kind && operand !== null ? { id, kind, range, operand, ...style } : null;
    }
    case 'containsText':
      return rule.attrs.operator === 'containsText' && rule.attrs.text ? { id, kind: 'contains', range, operand: rule.attrs.text, ...style } : null;
    default:
      return null;
  }
}

/** Conditional formatting of one worksheet element. `idPrefix` makes the rule ids unique across sheets. */
export function readConditionalFormats(ws: XmlElement, dxfs: readonly Dxf[], idPrefix: string): ReadResult {
  const result: ReadResult = { rules: [], unsupported: 0 };
  for (const block of childElements(ws, 'conditionalFormatting')) {
    const blockRanges = ranges(block.attrs.sqref);
    for (const rule of childElements(block, 'cfRule')) {
      const made = blockRanges.map((range, i) => ruleFor(rule, `${idPrefix}-${result.rules.length + i + 1}`, range, dxfs));
      if (blockRanges.length === 0 || made.some((m) => m === null)) result.unsupported += 1;
      result.rules.push(...made.filter((m): m is ConditionalRule => m !== null));
    }
  }
  return result;
}
