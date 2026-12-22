import type { CellErrorCode } from '../engine/workbook-model';

/** BIFF8 record ids used by the `.xls` reader and writer. */
export const REC = {
  BOF: 0x0809,
  EOF: 0x000a,
  CONTINUE: 0x003c,
  CODEPAGE: 0x0042,
  DATEMODE: 0x0022,
  FILEPASS: 0x002f,
  WINDOW1: 0x003d,
  FONT: 0x0031,
  FORMAT: 0x041e,
  XF: 0x00e0,
  STYLE: 0x0293,
  BOUNDSHEET: 0x0085,
  SST: 0x00fc,
  EXTSST: 0x00ff,
  NAME: 0x0018,
  DIMENSIONS: 0x0200,
  ROW: 0x0208,
  COLINFO: 0x007d,
  WINDOW2: 0x023e,
  PANE: 0x0041,
  MERGEDCELLS: 0x00e5,
  LABELSST: 0x00fd,
  LABEL: 0x0204,
  NUMBER: 0x0203,
  RK: 0x027e,
  MULRK: 0x00bd,
  BOOLERR: 0x0205,
  FORMULA: 0x0006,
  STRING: 0x0207,
  SHRFMLA: 0x04bc,
  ARRAY: 0x0221,
  TABLE: 0x0236,
  BLANK: 0x0201,
  MULBLANK: 0x00be,
  NOTE: 0x001c,
  OBJ: 0x005d,
  MSODRAWING: 0x00ec,
  CONDFMT: 0x01b0,
  DVAL: 0x01b2,
  HLINK: 0x01b8,
  AUTOFILTERINFO: 0x009d,
} as const;

export const BOF_GLOBALS = 0x0005;
export const BOF_WORKSHEET = 0x0010;
export const BOF_CHART = 0x0020;
export const MAX_RECORD_BODY = 8224;

export interface BiffRecord {
  id: number;
  offset: number;
  data: Uint8Array;
}

/** Splits a BIFF stream into records starting at `start`; stops at the end of the bytes. */
export function readRecords(stream: Uint8Array, start = 0): BiffRecord[] {
  const out: BiffRecord[] = [];
  let pos = start;
  while (pos + 4 <= stream.byteLength) {
    const id = stream[pos] | (stream[pos + 1] << 8);
    const len = stream[pos + 2] | (stream[pos + 3] << 8);
    out.push({ id, offset: pos, data: stream.subarray(pos + 4, Math.min(stream.byteLength, pos + 4 + len)) });
    pos += 4 + len;
  }
  return out;
}

export function u16(d: Uint8Array, o: number): number {
  return (d[o] | (d[o + 1] << 8)) >>> 0;
}

export function u32(d: Uint8Array, o: number): number {
  return (d[o] | (d[o + 1] << 8) | (d[o + 2] << 16) | (d[o + 3] << 24)) >>> 0;
}

export function f64(d: Uint8Array, o: number): number {
  return new DataView(d.buffer, d.byteOffset + o, 8).getFloat64(0, true);
}

export function decodeRk(rk: number): number {
  const divide = (rk & 1) !== 0;
  let value: number;
  if ((rk & 2) !== 0) {
    value = (rk | 0) >> 2;
  } else {
    const buf = new DataView(new ArrayBuffer(8));
    buf.setUint32(4, rk & 0xfffffffc, true);
    value = buf.getFloat64(0, true);
  }
  return divide ? value / 100 : value;
}

const ERRORS: Array<[number, CellErrorCode]> = [
  [0x07, '#DIV/0!'],
  [0x0f, '#VALUE!'],
  [0x17, '#REF!'],
  [0x1d, '#NAME?'],
  [0x24, '#NUM!'],
  [0x2a, '#N/A'],
];

/** `#NULL!` and unknown codes have no HOP equivalent and read as `#VALUE!`. */
export function errorFromBiff(code: number): CellErrorCode {
  return ERRORS.find(([c]) => c === code)?.[1] ?? '#VALUE!';
}

export function errorToBiff(code: CellErrorCode): number {
  return ERRORS.find(([, e]) => e === code)?.[0] ?? 0x0f;
}

function decodeChars(d: Uint8Array, o: number, count: number, wide: boolean): string {
  let s = '';
  for (let i = 0; i < count; i += 1) s += String.fromCharCode(wide ? u16(d, o + i * 2) : d[o + i]);
  return s;
}

/** Reads an XLUnicodeString (16-bit length) or ShortXLUnicodeString (8-bit length) inside one record. */
export function readRecordString(d: Uint8Array, o: number, shortLength: boolean): { text: string; size: number } {
  const count = shortLength ? d[o] : u16(d, o);
  const head = shortLength ? 1 : 2;
  const wide = (d[o + head] & 1) !== 0;
  const text = decodeChars(d, o + head + 1, count, wide);
  return { text, size: head + 1 + count * (wide ? 2 : 1) };
}

/** Reads strings that may run across CONTINUE records (SST); a split resumes with a fresh option byte. */
export class ContinuedReader {
  private chunk = 0;
  private pos = 0;

  constructor(private readonly chunks: Uint8Array[]) {}

  private ensure(): Uint8Array | null {
    while (this.chunk < this.chunks.length && this.pos >= this.chunks[this.chunk].byteLength) {
      this.chunk += 1;
      this.pos = 0;
    }
    return this.chunks[this.chunk] ?? null;
  }

  done(): boolean {
    return this.ensure() === null;
  }

  byte(): number {
    const c = this.ensure();
    if (!c) return 0;
    return c[this.pos++];
  }

  uint16(): number {
    return this.byte() | (this.byte() << 8);
  }

  uint32(): number {
    return (this.uint16() | (this.uint16() << 16)) >>> 0;
  }

  skip(n: number): void {
    for (let i = 0; i < n; i += 1) this.byte();
  }

  unicodeString(): string {
    const count = this.uint16();
    const flags = this.byte();
    const runs = (flags & 8) !== 0 ? this.uint16() : 0;
    const ext = (flags & 4) !== 0 ? this.uint32() : 0;
    let wide = (flags & 1) !== 0;
    let text = '';
    while (text.length < count) {
      const c = this.ensure();
      if (!c) break;
      if (this.pos >= c.byteLength) continue;
      text += String.fromCharCode(wide ? c[this.pos] | (c[this.pos + 1] << 8) : c[this.pos]);
      this.pos += wide ? 2 : 1;
      if (text.length < count && this.pos >= c.byteLength && this.chunk + 1 < this.chunks.length) {
        this.chunk += 1;
        this.pos = 0;
        wide = (this.byte() & 1) !== 0;
      }
    }
    this.skip(runs * 4 + ext);
    return text;
  }
}
