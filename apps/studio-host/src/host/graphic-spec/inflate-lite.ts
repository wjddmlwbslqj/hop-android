/**
 * Complete raw-DEFLATE decoder (RFC 1951: stored, fixed and dynamic blocks) with hard output limits so
 * a hostile picture description cannot blow up memory. Never throws; returns null on any damage.
 * Re-exported from deflate-lite.ts, which is the import path the rest of the code uses.
 */
import { CL_ORDER, DIST_BASE, DIST_EXTRA, LEN_BASE, LEN_EXTRA } from './deflate-tables';

interface Huffman {
  counts: Uint16Array;
  symbols: Uint16Array;
}

function buildHuffman(lengths: ArrayLike<number>, n: number): Huffman | null {
  const counts = new Uint16Array(16);
  for (let i = 0; i < n; i += 1) counts[lengths[i]] += 1;
  counts[0] = 0;
  let left = 1;
  for (let len = 1; len < 16; len += 1) {
    left = (left << 1) - counts[len];
    if (left < 0) return null; // over-subscribed
  }
  const offsets = new Uint16Array(16);
  for (let len = 1; len < 15; len += 1) offsets[len + 1] = offsets[len] + counts[len];
  const symbols = new Uint16Array(n);
  for (let sym = 0; sym < n; sym += 1) {
    if (lengths[sym] !== 0) symbols[offsets[lengths[sym]]++] = sym;
  }
  return { counts, symbols };
}

let fixedTables: { lit: Huffman; dist: Huffman } | null = null;

function getFixedTables(): { lit: Huffman; dist: Huffman } {
  if (fixedTables) return fixedTables;
  const lengths = new Uint8Array(288);
  lengths.fill(8, 0, 144);
  lengths.fill(9, 144, 256);
  lengths.fill(7, 256, 280);
  lengths.fill(8, 280, 288);
  const dist = new Uint8Array(30).fill(5);
  fixedTables = { lit: buildHuffman(lengths, 288)!, dist: buildHuffman(dist, 30)! };
  return fixedTables;
}

class InflateError extends Error {}

class BitReader {
  private pos = 0;
  private acc = 0;
  private bits = 0;
  constructor(private readonly data: Uint8Array) {}

  bit(): number {
    if (this.bits === 0) {
      if (this.pos >= this.data.length) throw new InflateError('eof');
      this.acc = this.data[this.pos++];
      this.bits = 8;
    }
    const v = this.acc & 1;
    this.acc >>>= 1;
    this.bits -= 1;
    return v;
  }

  read(count: number): number {
    let v = 0;
    for (let i = 0; i < count; i += 1) v |= this.bit() << i;
    return v;
  }

  alignToByte(): void {
    this.bits = 0;
    this.acc = 0;
  }

  bytes(count: number): Uint8Array {
    if (this.pos + count > this.data.length) throw new InflateError('eof');
    const slice = this.data.subarray(this.pos, this.pos + count);
    this.pos += count;
    return slice;
  }

  decode(table: Huffman): number {
    let code = 0;
    let first = 0;
    let index = 0;
    for (let len = 1; len < 16; len += 1) {
      code |= this.bit();
      const count = table.counts[len];
      if (code - count < first) return table.symbols[index + (code - first)];
      index += count;
      first += count;
      first <<= 1;
      code <<= 1;
    }
    throw new InflateError('bad code');
  }
}

class Sink {
  private buf = new Uint8Array(1024);
  length = 0;
  constructor(private readonly limit: number) {}

  private ensure(extra: number): void {
    if (this.length + extra > this.limit) throw new InflateError('output limit');
    if (this.length + extra <= this.buf.length) return;
    const next = new Uint8Array(Math.min(this.limit, Math.max(this.buf.length * 2, this.length + extra)));
    next.set(this.buf.subarray(0, this.length));
    this.buf = next;
  }

  push(byte: number): void {
    this.ensure(1);
    this.buf[this.length++] = byte;
  }

  pushAll(bytes: Uint8Array): void {
    this.ensure(bytes.length);
    this.buf.set(bytes, this.length);
    this.length += bytes.length;
  }

  copy(distance: number, length: number): void {
    if (distance > this.length) throw new InflateError('bad distance');
    this.ensure(length);
    for (let i = 0; i < length; i += 1) {
      this.buf[this.length] = this.buf[this.length - distance];
      this.length += 1;
    }
  }

  result(): Uint8Array {
    return this.buf.slice(0, this.length);
  }
}

function readDynamicTables(reader: BitReader): { lit: Huffman; dist: Huffman } {
  const nlen = reader.read(5) + 257;
  const ndist = reader.read(5) + 1;
  const ncode = reader.read(4) + 4;
  if (nlen > 286 || ndist > 30) throw new InflateError('bad counts');
  const clLengths = new Uint8Array(19);
  for (let i = 0; i < ncode; i += 1) clLengths[CL_ORDER[i]] = reader.read(3);
  const clTable = buildHuffman(clLengths, 19);
  if (!clTable) throw new InflateError('bad code lengths');
  const lengths = new Uint8Array(nlen + ndist);
  let index = 0;
  while (index < nlen + ndist) {
    const sym = reader.decode(clTable);
    if (sym < 16) {
      lengths[index++] = sym;
      continue;
    }
    let repeat: number;
    let value = 0;
    if (sym === 16) {
      if (index === 0) throw new InflateError('no previous length');
      value = lengths[index - 1];
      repeat = 3 + reader.read(2);
    } else if (sym === 17) repeat = 3 + reader.read(3);
    else repeat = 11 + reader.read(7);
    if (index + repeat > nlen + ndist) throw new InflateError('too many lengths');
    lengths.fill(value, index, index + repeat);
    index += repeat;
  }
  if (lengths[256] === 0) throw new InflateError('no end-of-block');
  const lit = buildHuffman(lengths.subarray(0, nlen), nlen);
  const dist = buildHuffman(lengths.subarray(nlen), ndist);
  if (!lit || !dist) throw new InflateError('bad tables');
  return { lit, dist };
}

function inflateBlock(reader: BitReader, sink: Sink, tables: { lit: Huffman; dist: Huffman }): void {
  for (;;) {
    const sym = reader.decode(tables.lit);
    if (sym < 256) {
      sink.push(sym);
    } else if (sym === 256) {
      return;
    } else {
      const li = sym - 257;
      if (li >= LEN_BASE.length) throw new InflateError('bad length symbol');
      const length = LEN_BASE[li] + reader.read(LEN_EXTRA[li]);
      const di = reader.decode(tables.dist);
      if (di >= DIST_BASE.length) throw new InflateError('bad distance symbol');
      const distance = DIST_BASE[di] + reader.read(DIST_EXTRA[di]);
      sink.copy(distance, length);
    }
  }
}

/**
 * Raw INFLATE. Returns null on any malformed/truncated input or when the output would exceed
 * `maxOutputBytes`. Never throws.
 */
export function inflateRawSync(data: Uint8Array, maxOutputBytes: number): Uint8Array | null {
  try {
    const reader = new BitReader(data);
    const sink = new Sink(maxOutputBytes);
    let final = 0;
    do {
      final = reader.bit();
      const type = reader.read(2);
      if (type === 0) {
        reader.alignToByte();
        const header = reader.bytes(4);
        const len = header[0] | (header[1] << 8);
        const nlen = header[2] | (header[3] << 8);
        if ((len ^ 0xffff) !== nlen) return null;
        sink.pushAll(reader.bytes(len));
      } else if (type === 1) {
        inflateBlock(reader, sink, getFixedTables());
      } else if (type === 2) {
        inflateBlock(reader, sink, readDynamicTables(reader));
      } else {
        return null;
      }
    } while (!final);
    return sink.result();
  } catch {
    return null;
  }
}
