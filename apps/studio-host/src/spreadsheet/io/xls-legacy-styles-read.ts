import type { CellStyle } from '../engine/workbook-model';
import { readRecordString, u16, u32 } from './biff-records';

/** Number formats BIFF8 files reference by id without a FORMAT record (same ids as `.xlsx`). */
export const XLS_BUILTIN_NUM_FMTS: Readonly<Record<number, string>> = {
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

const AUTOMATIC_COLORS = new Set([0x08, 0x40, 0x7fff]);

interface FontInfo {
  style: CellStyle;
  colored: boolean;
}

export interface XfInfo {
  style: CellStyle;
  /** Borders, fills or font colors that the reader does not carry over. */
  dropsFormatting: boolean;
}

/** Collects FONT / FORMAT / XF records of the globals substream and resolves each XF to a cell style. */
export class XlsStyleTable {
  private readonly fonts: FontInfo[] = [];
  private readonly formats = new Map<number, string>();
  readonly xfs: XfInfo[] = [];

  addFont(d: Uint8Array): void {
    const flags = u16(d, 2);
    const style: CellStyle = { fontSizePt: u16(d, 0) / 20 };
    if (u16(d, 6) >= 700) style.bold = true;
    if (flags & 0x02) style.italic = true;
    if (flags & 0x08) style.strikethrough = true;
    if (d[10] !== 0) style.underline = true;
    const name = readRecordString(d, 14, true).text;
    if (name) style.fontFamily = name;
    this.fonts.push({ style, colored: !AUTOMATIC_COLORS.has(u16(d, 4)) });
  }

  addFormat(d: Uint8Array): void {
    this.formats.set(u16(d, 0), readRecordString(d, 2, false).text);
  }

  addXf(d: Uint8Array): void {
    const fontIndex = u16(d, 0);
    const font = this.fonts[fontIndex >= 4 ? fontIndex - 1 : fontIndex];
    const style: CellStyle = { ...(font?.style ?? {}) };
    const numFmt = this.formats.get(u16(d, 2)) ?? XLS_BUILTIN_NUM_FMTS[u16(d, 2)];
    if (numFmt && numFmt !== 'General') style.numFmt = numFmt;
    applyAlignment(style, d[6]);
    const borders = u32(d, 10) & 0xffff;
    const pattern = (u32(d, 14) >>> 26) & 0x3f;
    this.xfs.push({ style, dropsFormatting: borders !== 0 || pattern !== 0 || Boolean(font?.colored) });
  }

  /** Style of a cell XF, without the workbook-wide default font so plain cells stay unstyled. */
  cellStyle(xfIndex: number): CellStyle | undefined {
    const xf = this.xfs[xfIndex];
    if (!xf) return undefined;
    const base = this.fonts[0]?.style;
    const style: CellStyle = { ...xf.style };
    if (base?.fontFamily === style.fontFamily) delete style.fontFamily;
    if (base?.fontSizePt === style.fontSizePt) delete style.fontSizePt;
    return Object.keys(style).length > 0 ? style : undefined;
  }
}

function applyAlignment(style: CellStyle, align: number): void {
  const horizontal = align & 0x07;
  if (horizontal === 1) style.hAlign = 'left';
  else if (horizontal === 2) style.hAlign = 'center';
  else if (horizontal === 3) style.hAlign = 'right';
  if (align & 0x08) style.wrap = true;
  const vertical = (align >> 4) & 0x07;
  if (vertical === 0) style.vAlign = 'top';
  else if (vertical === 1) style.vAlign = 'middle';
}
