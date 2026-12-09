import { escapeXml } from '../../core/docx/xml';
import type { CellStyle, Workbook } from '../engine/workbook-model';

/**
 * `xl/styles.xml` writer: registers the distinct fonts / fills / borders / number formats / cell formats of a
 * workbook and (for conditional formatting) the differential formats (`dxfs`).
 */

const BUILTIN_FMT_IDS: Record<string, number> = {
  General: 0,
  '0': 1,
  '0.00': 2,
  '#,##0': 3,
  '#,##0.00': 4,
  '0%': 9,
  '0.00%': 10,
  '0.00E+00': 11,
  'yyyy-mm-dd': 14,
  'hh:mm': 20,
};

const DEFAULT_FONT = '맑은 고딕';

/** `#RRGGBB` / `RRGGBB` / `AARRGGBB` -> `AARRGGBB` (opaque), null for anything else (`rgba(...)`, names). */
export function toArgb(hex?: string): string | null {
  if (!hex) return null;
  const clean = hex.trim().replace(/^#/, '').toUpperCase();
  if (!/^(?:[0-9A-F]{6}|[0-9A-F]{8})$/.test(clean)) return null;
  return clean.length === 6 ? `FF${clean}` : clean;
}

export interface StyleBook {
  /** `"<sheetIndex>:<row>:<col>"` -> index into `cellXfs`. */
  cellStyleIndex: Map<string, number>;
  /** Index of the differential format with this fill / font colour (registered on first use). */
  dxfId(bg: string | undefined, color: string | undefined): number;
  /** Final `styles.xml`; call after every sheet has registered its dxfs. */
  toXml(): string;
}

interface Registries {
  customFmts: Map<string, number>;
  fontKeys: Map<string, number>;
  fontsXml: string[];
  fillKeys: Map<string, number>;
  fillsXml: string[];
  borderKeys: Map<string, number>;
  bordersXml: string[];
  xfKeys: Map<string, number>;
  xfsXml: string[];
}

function createRegistries(): Registries {
  return {
    customFmts: new Map(),
    fontKeys: new Map([['default', 0]]),
    fontsXml: [`<font><sz val="11"/><name val="${DEFAULT_FONT}"/></font>`],
    fillKeys: new Map([['none', 0]]),
    fillsXml: ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'],
    borderKeys: new Map([['none', 0]]),
    bordersXml: ['<border><left/><right/><top/><bottom/><diagonal/></border>'],
    xfKeys: new Map([['default', 0]]),
    xfsXml: ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'],
  };
}

function numFmtIdFor(reg: Registries, numFmt: string | undefined): number {
  if (!numFmt || numFmt === 'General') return 0;
  const builtin = BUILTIN_FMT_IDS[numFmt];
  if (builtin !== undefined) return builtin;
  const existing = reg.customFmts.get(numFmt);
  if (existing !== undefined) return existing;
  const id = 164 + reg.customFmts.size;
  reg.customFmts.set(numFmt, id);
  return id;
}

function fontIdFor(reg: Registries, style: CellStyle): number {
  const family = style.fontFamily ?? DEFAULT_FONT;
  const sig = JSON.stringify([family, style.fontSizePt ?? 11, Boolean(style.bold), Boolean(style.italic), Boolean(style.underline), Boolean(style.strikethrough), style.color ?? '']);
  const known = reg.fontKeys.get(sig);
  if (known !== undefined) return known;
  const id = reg.fontsXml.length;
  reg.fontKeys.set(sig, id);
  const argb = toArgb(style.color);
  reg.fontsXml.push(
    `<font>${style.bold ? '<b/>' : ''}${style.italic ? '<i/>' : ''}${style.underline ? '<u/>' : ''}${style.strikethrough ? '<strike/>' : ''}` +
      `<sz val="${style.fontSizePt ?? 11}"/>${argb ? `<color rgb="${argb}"/>` : ''}<name val="${escapeXml(family)}"/></font>`,
  );
  return id;
}

function fillIdFor(reg: Registries, bg: string | undefined): number {
  const argb = toArgb(bg);
  if (!argb) return 0;
  const known = reg.fillKeys.get(argb);
  if (known !== undefined) return known;
  const id = reg.fillsXml.length;
  reg.fillKeys.set(argb, id);
  reg.fillsXml.push(`<fill><patternFill patternType="solid"><fgColor rgb="${argb}"/><bgColor indexed="64"/></patternFill></fill>`);
  return id;
}

function borderIdFor(reg: Registries, borders: CellStyle['borders']): number {
  if (!borders || Object.keys(borders).length === 0) return 0;
  const sig = JSON.stringify(borders);
  const known = reg.borderKeys.get(sig);
  if (known !== undefined) return known;
  const id = reg.bordersXml.length;
  reg.borderKeys.set(sig, id);
  const side = (name: 'left' | 'right' | 'top' | 'bottom'): string => {
    const def = borders[name];
    if (!def) return `<${name}/>`;
    const col = toArgb(def.color);
    return `<${name} style="${def.style}">${col ? `<color rgb="${col}"/>` : '<color auto="1"/>'}</${name}>`;
  };
  reg.bordersXml.push(`<border>${side('left')}${side('right')}${side('top')}${side('bottom')}<diagonal/></border>`);
  return id;
}

function xfIdFor(reg: Registries, style: CellStyle, ids: { numFmtId: number; fontId: number; fillId: number; borderId: number }): number {
  const sig = `${ids.numFmtId}|${ids.fontId}|${ids.fillId}|${ids.borderId}|${style.hAlign ?? ''}|${Boolean(style.wrap)}`;
  const known = reg.xfKeys.get(sig);
  if (known !== undefined) return known;
  const id = reg.xfsXml.length;
  reg.xfKeys.set(sig, id);
  const alignAttr = [style.hAlign ? `horizontal="${style.hAlign}"` : '', style.wrap ? 'wrapText="1"' : ''].filter(Boolean).join(' ');
  const flags =
    `${ids.numFmtId ? ' applyNumberFormat="1"' : ''}${ids.fontId ? ' applyFont="1"' : ''}` +
    `${ids.fillId ? ' applyFill="1"' : ''}${ids.borderId ? ' applyBorder="1"' : ''}`;
  reg.xfsXml.push(
    `<xf numFmtId="${ids.numFmtId}" fontId="${ids.fontId}" fillId="${ids.fillId}" borderId="${ids.borderId}" xfId="0"${flags}` +
      `${alignAttr ? ` applyAlignment="1"><alignment ${alignAttr}/></xf>` : '/>'}`,
  );
  return id;
}

function registerStyle(reg: Registries, style: CellStyle | undefined): number {
  if (!style || Object.keys(style).length === 0) return 0;
  const numFmtId = numFmtIdFor(reg, style.numFmt);
  const fontId = fontIdFor(reg, style);
  const fillId = fillIdFor(reg, style.bg);
  const borderId = borderIdFor(reg, style.borders);
  return xfIdFor(reg, style, { numFmtId, fontId, fillId, borderId });
}

/** `<dxf>` of a conditional rule: font colour and a solid fill (the colour of a dxf fill lives in `bgColor`). */
function buildDxfXml(bg: string | undefined, color: string | undefined): string {
  const fg = toArgb(color);
  const fill = toArgb(bg);
  return (
    `<dxf>${fg ? `<font><color rgb="${fg}"/></font>` : ''}` +
    `${fill ? `<fill><patternFill patternType="solid"><fgColor rgb="${fill}"/><bgColor rgb="${fill}"/></patternFill></fill>` : ''}</dxf>`
  );
}

function buildStylesXml(reg: Registries, dxfs: string[]): string {
  const numFmts =
    reg.customFmts.size > 0
      ? `<numFmts count="${reg.customFmts.size}">${[...reg.customFmts.entries()]
          .map(([code, id]) => `<numFmt numFmtId="${id}" formatCode="${escapeXml(code)}"/>`)
          .join('')}</numFmts>`
      : '';
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${numFmts}` +
    `<fonts count="${reg.fontsXml.length}">${reg.fontsXml.join('')}</fonts>` +
    `<fills count="${reg.fillsXml.length}">${reg.fillsXml.join('')}</fills>` +
    `<borders count="${reg.bordersXml.length}">${reg.bordersXml.join('')}</borders>` +
    `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
    `<cellXfs count="${reg.xfsXml.length}">${reg.xfsXml.join('')}</cellXfs>` +
    `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>` +
    `${dxfs.length > 0 ? `<dxfs count="${dxfs.length}">${dxfs.join('')}</dxfs>` : ''}` +
    `</styleSheet>`
  );
}

export function createStyleBook(wb: Workbook): StyleBook {
  const reg = createRegistries();
  const cellStyleIndex = new Map<string, number>();
  wb.sheets.forEach((sheet, sIdx) => {
    for (const [key, cell] of Object.entries(sheet.cells)) {
      if (cell.style) cellStyleIndex.set(`${sIdx}:${key}`, registerStyle(reg, cell.style));
    }
  });
  const dxfs: string[] = [];
  const dxfKeys = new Map<string, number>();
  return {
    cellStyleIndex,
    dxfId(bg, color) {
      const xml = buildDxfXml(bg, color);
      const known = dxfKeys.get(xml);
      if (known !== undefined) return known;
      dxfKeys.set(xml, dxfs.length);
      dxfs.push(xml);
      return dxfs.length - 1;
    },
    toXml: () => buildStylesXml(reg, dxfs),
  };
}
