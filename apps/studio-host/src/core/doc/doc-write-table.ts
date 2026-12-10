const DEFAULT_FONT = 'Times New Roman';
const STI_NORMAL = 0;
const STK_PARAGRAPH = 1;
const ISTD_NIL = 0x0fff;

class ByteWriter {
  private readonly bytes: number[] = [];

  u8(value: number): this {
    this.bytes.push(value & 0xff);
    return this;
  }

  u16(value: number): this {
    return this.u8(value).u8(value >> 8);
  }

  u32(value: number): this {
    return this.u16(value & 0xffff).u16(value >>> 16);
  }

  utf16z(text: string): this {
    for (let i = 0; i < text.length; i += 1) this.u16(text.charCodeAt(i));
    return this.u16(0);
  }

  zeros(count: number): this {
    for (let i = 0; i < count; i += 1) this.u8(0);
    return this;
  }

  bytesOf(tail: ByteWriter): Uint8Array {
    return Uint8Array.from([...this.bytes, ...tail.toBytes()]);
  }

  get length(): number {
    return this.bytes.length;
  }

  toBytes(): Uint8Array {
    return Uint8Array.from(this.bytes);
  }
}

function normalStyle(): Uint8Array {
  const name = 'Normal';
  const std = new ByteWriter()
    .u16(STI_NORMAL)
    .u16(STK_PARAGRAPH | (ISTD_NIL << 4))
    .u16(2)
    .u16(0)
    .u16(0)
    .u16(name.length)
    .utf16z(name)
    .u16(2).u16(0)
    .u16(0);
  return new ByteWriter().u16(std.length).bytesOf(std);
}

/** STSH holding only the Normal paragraph style. */
export function buildStyleSheet(): Uint8Array {
  const stshi = new ByteWriter()
    .u16(1)
    .u16(10)
    .u16(1)
    .u16(0x5b)
    .u16(0x0f)
    .u16(0)
    .u16(0).u16(0).u16(0);
  return Uint8Array.from([...new ByteWriter().u16(stshi.length).bytesOf(stshi), ...normalStyle()]);
}

/** SttbfFfn with one TrueType font. */
export function buildFontTable(): Uint8Array {
  const ffn = new ByteWriter()
    .u8(0x16)
    .u16(400)
    .u8(0)
    .u8(0)
    .zeros(10)
    .zeros(24)
    .utf16z(DEFAULT_FONT);
  return new ByteWriter().u16(1).u16(0).u8(ffn.length - 1).bytesOf(ffn);
}

/** Clx with a single uncompressed (UTF-16) piece covering CPs [0, ccp). */
export function buildClx(ccp: number, fcText: number): Uint8Array {
  const plcPcd = new ByteWriter().u32(0).u32(ccp).u16(0).u32(fcText).u16(0);
  return new ByteWriter().u8(0x02).u32(plcPcd.length).bytesOf(plcPcd);
}
