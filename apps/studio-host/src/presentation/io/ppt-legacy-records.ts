/** MS-PPT / OfficeArt record encoding: an 8-byte header (ver/instance, type, length) followed by the body. */
export const RT = {
  document: 0x03e8,
  documentAtom: 0x03e9,
  endDocument: 0x03ea,
  slide: 0x03ee,
  slideAtom: 0x03ef,
  slidePersistAtom: 0x03f3,
  environment: 0x03f2,
  mainMaster: 0x03f8,
  drawingGroup: 0x040b,
  drawing: 0x040c,
  colorScheme: 0x07f0,
  fontCollection: 0x07d5,
  textHeaderAtom: 0x0f9f,
  textCharsAtom: 0x0fa0,
  styleTextPropAtom: 0x0fa1,
  fontEntityAtom: 0x0fb7,
  slideListWithText: 0x0ff0,
  userEditAtom: 0x0ff5,
  currentUserAtom: 0x0ff6,
  persistDirectoryAtom: 0x1772,
} as const;

export const OFFICE_ART = {
  dggContainer: 0xf000,
  dgContainer: 0xf002,
  spgrContainer: 0xf003,
  spContainer: 0xf004,
  fdggBlock: 0xf006,
  fdg: 0xf008,
  fspgr: 0xf009,
  fsp: 0xf00a,
  fopt: 0xf00b,
  clientTextbox: 0xf00d,
  clientAnchor: 0xf010,
} as const;

const CONTAINER_VERSION = 0x0f;

/** Little-endian byte builder for record bodies. */
export class Bytes {
  private readonly parts: number[] = [];
  u8(v: number): this { this.parts.push(v & 0xff); return this; }
  u16(v: number): this { return this.u8(v).u8(v >>> 8); }
  u32(v: number): this { return this.u16(v & 0xffff).u16(v >>> 16); }
  i16(v: number): this { return this.u16(v & 0xffff); }
  utf16(text: string): this {
    for (let i = 0; i < text.length; i += 1) this.u16(text.charCodeAt(i));
    return this;
  }
  zeros(count: number): this {
    for (let i = 0; i < count; i += 1) this.u8(0);
    return this;
  }
  done(): Uint8Array { return Uint8Array.from(this.parts); }
}

export function concatBytes(parts: Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((sum, p) => sum + p.byteLength, 0));
  let pos = 0;
  for (const part of parts) {
    out.set(part, pos);
    pos += part.byteLength;
  }
  return out;
}

export function atom(type: number, body: Uint8Array, opts: { version?: number; instance?: number } = {}): Uint8Array {
  const header = new Bytes()
    .u16(((opts.instance ?? 0) << 4) | ((opts.version ?? 0) & 0x0f))
    .u16(type)
    .u32(body.byteLength)
    .done();
  return concatBytes([header, body]);
}

export function container(type: number, children: Uint8Array[], instance = 0): Uint8Array {
  return atom(type, concatBytes(children), { version: CONTAINER_VERSION, instance });
}
