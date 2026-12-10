import type { CellStyle } from '../engine/workbook-model';
import { REC } from './biff-records';
import { body, unicodeString, type ByteWriter } from './biff-writer';

const DEFAULT_FONT = { name: 'Arial', sizePt: 10 };
const FIRST_CUSTOM_FORMAT = 164;
const FIRST_CELL_XF = 21;
const DEFAULT_CELL_XF = 15;
const COLORS_DEFAULT = 0x20c0;
const BUILTIN_STYLE_XFS: Array<[xf: number, builtinId: number, numFmt: number]> = [
  [16, 3, 43],
  [17, 6, 41],
  [18, 4, 44],
  [19, 7, 42],
  [20, 5, 9],
];

interface FontSpec {
  name: string;
  sizePt: number;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
}

/** True when the style carries something BIFF output here does not write (colors, fills, borders). */
export function styleLosesFormatting(style: CellStyle | undefined): boolean {
  return Boolean(style && (style.color || style.bg || (style.borders && Object.keys(style.borders).length > 0)));
}

/** Assigns FONT / FORMAT / XF indexes to cell styles and writes the matching globals records. */
export class XlsStyleWriter {
  private readonly fonts = new Map<string, number>();
  private readonly fontSpecs: FontSpec[] = [];
  private readonly formats = new Map<string, number>();
  private readonly xfs = new Map<string, number>();
  private readonly xfBodies: ByteWriter[] = [];

  xfFor(style: CellStyle | undefined): number {
    if (!style) return DEFAULT_CELL_XF;
    const font = this.fontIndex(style);
    const fmt = this.formatIndex(style.numFmt);
    const align = alignmentByte(style);
    if (font === 0 && fmt === 0 && align === 0x20) return DEFAULT_CELL_XF;
    const key = `${font}|${fmt}|${align}`;
    const known = this.xfs.get(key);
    if (known !== undefined) return known;
    const index = FIRST_CELL_XF + this.xfBodies.length;
    this.xfs.set(key, index);
    this.xfBodies.push(xfBody(font, fmt, 0x0001, align, 0xfc));
    return index;
  }

  private fontIndex(style: CellStyle): number {
    const spec: FontSpec = {
      name: style.fontFamily || DEFAULT_FONT.name,
      sizePt: style.fontSizePt || DEFAULT_FONT.sizePt,
      bold: Boolean(style.bold),
      italic: Boolean(style.italic),
      underline: Boolean(style.underline),
      strike: Boolean(style.strikethrough),
    };
    const key = JSON.stringify(spec);
    if (key === JSON.stringify(defaultFontSpec())) return 0;
    const known = this.fonts.get(key);
    if (known !== undefined) return known;
    const record = 4 + this.fontSpecs.length;
    const index = record >= 4 ? record + 1 : record;
    this.fonts.set(key, index);
    this.fontSpecs.push(spec);
    return index;
  }

  private formatIndex(numFmt: string | undefined): number {
    if (!numFmt || numFmt === 'General') return 0;
    const known = this.formats.get(numFmt);
    if (known !== undefined) return known;
    const id = FIRST_CUSTOM_FORMAT + this.formats.size;
    this.formats.set(numFmt, id);
    return id;
  }

  /** FONT, FORMAT, XF and STYLE records, in the order BIFF8 globals expect them. */
  writeRecords(out: ByteWriter): void {
    for (let i = 0; i < 4; i += 1) out.record(REC.FONT, fontBody(defaultFontSpec()));
    for (const spec of this.fontSpecs) out.record(REC.FONT, fontBody(spec));
    for (const [code, id] of this.formats) out.record(REC.FORMAT, body().u16(id).bytes(unicodeString(code, false).toBytes()));
    out.record(REC.XF, xfBody(0, 0, 0xfff5, 0x20, 0));
    for (let i = 1; i < DEFAULT_CELL_XF; i += 1) out.record(REC.XF, xfBody(i < 3 ? 1 : 0, 0, 0xfff5, 0x20, 0xf4));
    out.record(REC.XF, xfBody(0, 0, 0x0001, 0x20, 0));
    for (const [, , fmt] of BUILTIN_STYLE_XFS) out.record(REC.XF, xfBody(1, fmt, 0xfff5, 0x20, 0xf8));
    for (const xf of this.xfBodies) out.record(REC.XF, xf);
    out.record(REC.STYLE, body().u16(0x8000).u8(0).u8(0xff));
    for (const [xf, id] of BUILTIN_STYLE_XFS) out.record(REC.STYLE, body().u16(0x8000 | xf).u8(id).u8(0xff));
  }
}

function defaultFontSpec(): FontSpec {
  return { name: DEFAULT_FONT.name, sizePt: DEFAULT_FONT.sizePt, bold: false, italic: false, underline: false, strike: false };
}

function fontBody(spec: FontSpec): ByteWriter {
  const flags = (spec.italic ? 0x02 : 0) | (spec.strike ? 0x08 : 0);
  return body()
    .u16(Math.round(spec.sizePt * 20))
    .u16(flags)
    .u16(0x7fff)
    .u16(spec.bold ? 700 : 400)
    .u16(0)
    .u8(spec.underline ? 1 : 0)
    .u8(0)
    .u8(0)
    .u8(0)
    .bytes(unicodeString(spec.name.slice(0, 255), true).toBytes());
}

function alignmentByte(style: CellStyle): number {
  const horizontal = style.hAlign === 'left' ? 1 : style.hAlign === 'center' ? 2 : style.hAlign === 'right' ? 3 : 0;
  const vertical = style.vAlign === 'top' ? 0 : style.vAlign === 'middle' ? 1 : 2;
  return horizontal | (style.wrap ? 0x08 : 0) | (vertical << 4);
}

function xfBody(font: number, fmt: number, flags: number, align: number, used: number): ByteWriter {
  return body().u16(font).u16(fmt).u16(flags).u8(align).u8(0).u8(0).u8(used).u32(0).u32(0).u16(COLORS_DEFAULT);
}
