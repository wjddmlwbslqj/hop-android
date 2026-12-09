/**
 * Tiny synchronous raw-DEFLATE (RFC 1951) codec for the graphic-spec carrier.
 *
 * Why not CompressionStream: the carrier must be encoded/decoded synchronously inside editor
 * operations and in Node-based unit tests, and CompressionStream is async. The compressed payload is
 * a few KB at most, so a small LZ77 + fixed-Huffman encoder is plenty. The decoder is a complete
 * inflate (stored, fixed and dynamic blocks) with hard output/input limits so a hostile description
 * cannot blow up memory.
 */

import { DIST_BASE, DIST_EXTRA, LEN_BASE, LEN_EXTRA } from './deflate-tables';

export { inflateRawSync } from './inflate-lite';

const MAX_MATCH = 258;
const WINDOW = 32768;
const HASH_SIZE = 1 << 15;
const MAX_CHAIN = 32;

class BitWriter {
  private bytes: number[] = [];
  private acc = 0;
  private bits = 0;

  write(value: number, count: number): void {
    this.acc |= value << this.bits;
    this.bits += count;
    while (this.bits >= 8) {
      this.bytes.push(this.acc & 0xff);
      this.acc >>>= 8;
      this.bits -= 8;
    }
  }

  /** Huffman codes are packed MSB first. */
  writeCode(code: number, length: number): void {
    let reversed = 0;
    for (let i = 0; i < length; i += 1) reversed |= ((code >>> i) & 1) << (length - 1 - i);
    this.write(reversed, length);
  }

  finish(): Uint8Array {
    if (this.bits > 0) this.bytes.push(this.acc & 0xff);
    this.acc = 0;
    this.bits = 0;
    return Uint8Array.from(this.bytes);
  }
}

function writeFixedLiteral(out: BitWriter, symbol: number): void {
  if (symbol < 144) out.writeCode(0x30 + symbol, 8);
  else if (symbol < 256) out.writeCode(0x190 + (symbol - 144), 9);
  else if (symbol < 280) out.writeCode(symbol - 256, 7);
  else out.writeCode(0xc0 + (symbol - 280), 8);
}

function indexOfBase(table: number[], value: number): number {
  let lo = 0;
  let hi = table.length - 1;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (table[mid] <= value) lo = mid;
    else hi = mid - 1;
  }
  return lo;
}

function hash3(data: Uint8Array, i: number): number {
  return ((data[i] << 10) ^ (data[i + 1] << 5) ^ data[i + 2]) & (HASH_SIZE - 1);
}

function storedBlocks(data: Uint8Array): Uint8Array {
  const chunks: number[] = [];
  let pos = 0;
  do {
    const len = Math.min(0xffff, data.length - pos);
    const final = pos + len >= data.length ? 1 : 0;
    chunks.push(final, len & 0xff, len >>> 8, ~len & 0xff, (~len >>> 8) & 0xff);
    for (let i = 0; i < len; i += 1) chunks.push(data[pos + i]);
    pos += len;
  } while (pos < data.length);
  return Uint8Array.from(chunks);
}

/** Raw DEFLATE: LZ77 with hash chains + one fixed-Huffman block (stored blocks if that is smaller). */
export function deflateRawSync(data: Uint8Array): Uint8Array {
  const out = new BitWriter();
  out.write(1, 1); // BFINAL
  out.write(1, 2); // BTYPE = fixed Huffman
  const head = new Int32Array(HASH_SIZE).fill(-1);
  const prev = new Int32Array(data.length).fill(-1);
  let i = 0;
  while (i < data.length) {
    let bestLen = 0;
    let bestDist = 0;
    if (i + 2 < data.length) {
      const h = hash3(data, i);
      let candidate = head[h];
      let chain = 0;
      while (candidate >= 0 && i - candidate <= WINDOW && chain < MAX_CHAIN) {
        let len = 0;
        const max = Math.min(MAX_MATCH, data.length - i);
        while (len < max && data[candidate + len] === data[i + len]) len += 1;
        if (len > bestLen) {
          bestLen = len;
          bestDist = i - candidate;
          if (len === max) break;
        }
        candidate = prev[candidate];
        chain += 1;
      }
    }
    const advance = bestLen >= 3 ? bestLen : 1;
    if (bestLen >= 3) {
      const lenIdx = indexOfBase(LEN_BASE, bestLen);
      writeFixedLiteral(out, 257 + lenIdx);
      if (LEN_EXTRA[lenIdx] > 0) out.write(bestLen - LEN_BASE[lenIdx], LEN_EXTRA[lenIdx]);
      const distIdx = indexOfBase(DIST_BASE, bestDist);
      out.writeCode(distIdx, 5);
      if (DIST_EXTRA[distIdx] > 0) out.write(bestDist - DIST_BASE[distIdx], DIST_EXTRA[distIdx]);
    } else {
      writeFixedLiteral(out, data[i]);
    }
    for (let k = 0; k < advance; k += 1) {
      const pos = i + k;
      if (pos + 2 < data.length) {
        const h = hash3(data, pos);
        prev[pos] = head[h];
        head[h] = pos;
      }
    }
    i += advance;
  }
  writeFixedLiteral(out, 256);
  const compressed = out.finish();
  return compressed.length < data.length + 5 ? compressed : storedBlocks(data);
}
