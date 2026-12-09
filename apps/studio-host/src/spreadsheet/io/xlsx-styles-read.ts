import { childElements, firstChild, parseXml, type XmlElement } from '../../core/docx/xml';
import type { CellBorders, CellStyle } from '../engine/workbook-model';

const BUILTIN_NUM_FMTS: Record<number, string> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  14: 'yyyy-mm-dd',
  15: 'dd-mmm-yy',
  16: 'dd-mmm',
  17: 'mmm-yy',
  20: 'hh:mm',
  21: 'hh:mm:ss',
  22: 'yyyy-mm-dd hh:mm',
};

function normalizeArgb(rgb?: string): string | undefined {
  if (!rgb) return undefined;
  const clean = rgb.trim().replace(/^#/, '');
  if (clean.length === 8) return `#${clean.slice(2)}`;
  if (clean.length === 6) return `#${clean}`;
  return undefined;
}

function readNumFmts(ss: XmlElement): Record<number, string> {
  const numFmts = { ...BUILTIN_NUM_FMTS };
  for (const nf of childElements(firstChild(ss, 'numFmts'), 'numFmt')) {
    const id = Number(nf.attrs.numFmtId);
    if (Number.isFinite(id) && nf.attrs.formatCode) numFmts[id] = nf.attrs.formatCode;
  }
  return numFmts;
}

function readFont(f: XmlElement): Partial<CellStyle> {
  const sz = Number(firstChild(f, 'sz')?.attrs.val);
  const name = firstChild(f, 'name')?.attrs.val;
  const color = normalizeArgb(firstChild(f, 'color')?.attrs.rgb);
  return {
    ...(name ? { fontFamily: name } : {}),
    ...(Number.isFinite(sz) && sz > 0 ? { fontSizePt: sz } : {}),
    ...(firstChild(f, 'b') ? { bold: true } : {}),
    ...(firstChild(f, 'i') ? { italic: true } : {}),
    ...(firstChild(f, 'u') ? { underline: true } : {}),
    ...(firstChild(f, 'strike') ? { strikethrough: true } : {}),
    ...(color ? { color } : {}),
  };
}

function readFill(fill: XmlElement): string | undefined {
  const pat = firstChild(fill, 'patternFill');
  if (!pat || pat.attrs.patternType === 'none' || pat.attrs.patternType === 'gray125') return undefined;
  return normalizeArgb(firstChild(pat, 'fgColor')?.attrs.rgb);
}

function readBorder(b: XmlElement): CellBorders | undefined {
  const out: CellBorders = {};
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const sEl = firstChild(b, side);
    const st = sEl?.attrs.style;
    if (!st || st === 'none') continue;
    const col = normalizeArgb(firstChild(sEl, 'color')?.attrs.rgb);
    out[side] = { style: st === 'double' ? 'double' : st === 'medium' || st === 'thick' ? 'medium' : 'thin', ...(col ? { color: col } : {}) };
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

interface StyleParts {
  numFmts: Record<number, string>;
  fonts: Array<Partial<CellStyle>>;
  fills: Array<string | undefined>;
  borders: Array<CellBorders | undefined>;
}

function readXf(xf: XmlElement, parts: StyleParts): CellStyle {
  const font = parts.fonts[Number(xf.attrs.fontId)] ?? {};
  const bg = parts.fills[Number(xf.attrs.fillId)];
  const border = parts.borders[Number(xf.attrs.borderId)];
  const numFmt = parts.numFmts[Number(xf.attrs.numFmtId)];
  const alignEl = firstChild(xf, 'alignment');
  const h = alignEl?.attrs.horizontal;
  const hAlign = h === 'left' || h === 'center' || h === 'right' ? h : undefined;
  const wrap = alignEl?.attrs.wrapText === '1' || alignEl?.attrs.wrapText === 'true' ? true : undefined;
  return {
    ...font,
    ...(bg ? { bg } : {}),
    ...(border ? { borders: border } : {}),
    ...(numFmt && numFmt !== 'General' ? { numFmt } : {}),
    ...(hAlign ? { hAlign } : {}),
    ...(wrap ? { wrap } : {}),
  };
}

/** `cellXfs` of styles.xml as model styles (index = the `s` attribute of a cell). */
export function parseStyles(stylesXml: string | undefined): CellStyle[] {
  if (!stylesXml) return [];
  const root = parseXml(stylesXml);
  const ss = firstChild(root, 'styleSheet') ?? root;
  const parts: StyleParts = {
    numFmts: readNumFmts(ss),
    fonts: childElements(firstChild(ss, 'fonts'), 'font').map(readFont),
    fills: childElements(firstChild(ss, 'fills'), 'fill').map(readFill),
    borders: childElements(firstChild(ss, 'borders'), 'border').map(readBorder),
  };
  return childElements(firstChild(ss, 'cellXfs'), 'xf').map((xf) => readXf(xf, parts));
}
