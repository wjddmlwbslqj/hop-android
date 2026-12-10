/** Little-endian byte builder for BIFF record bodies and streams. */
export class ByteWriter {
  private buf = new Uint8Array(1024);
  private view = new DataView(this.buf.buffer);
  length = 0;

  private grow(extra: number): void {
    if (this.length + extra <= this.buf.byteLength) return;
    let size = this.buf.byteLength * 2;
    while (size < this.length + extra) size *= 2;
    const next = new Uint8Array(size);
    next.set(this.buf.subarray(0, this.length));
    this.buf = next;
    this.view = new DataView(next.buffer);
  }

  u8(v: number): this {
    this.grow(1);
    this.buf[this.length++] = v & 0xff;
    return this;
  }

  u16(v: number): this {
    this.grow(2);
    this.view.setUint16(this.length, v & 0xffff, true);
    this.length += 2;
    return this;
  }

  u32(v: number): this {
    this.grow(4);
    this.view.setUint32(this.length, v >>> 0, true);
    this.length += 4;
    return this;
  }

  f64(v: number): this {
    this.grow(8);
    this.view.setFloat64(this.length, v, true);
    this.length += 8;
    return this;
  }

  bytes(b: Uint8Array): this {
    this.grow(b.byteLength);
    this.buf.set(b, this.length);
    this.length += b.byteLength;
    return this;
  }

  utf16(text: string): this {
    for (let i = 0; i < text.length; i += 1) this.u16(text.charCodeAt(i));
    return this;
  }

  setU32At(offset: number, v: number): void {
    this.view.setUint32(offset, v >>> 0, true);
  }

  /** Appends one BIFF record (id, length, body). */
  record(id: number, body: ByteWriter | Uint8Array = new Uint8Array()): this {
    const data = body instanceof ByteWriter ? body.toBytes() : body;
    return this.u16(id).u16(data.byteLength).bytes(data);
  }

  toBytes(): Uint8Array {
    return this.buf.slice(0, this.length);
  }
}

export const body = (): ByteWriter => new ByteWriter();

/** XLUnicodeString (16-bit count) or ShortXLUnicodeString (8-bit count), always stored as UTF-16. */
export function unicodeString(text: string, shortLength: boolean): ByteWriter {
  const w = body();
  if (shortLength) w.u8(text.length);
  else w.u16(text.length);
  return w.u8(1).utf16(text);
}
