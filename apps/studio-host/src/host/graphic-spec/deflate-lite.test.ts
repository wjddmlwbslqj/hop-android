import { nodeDeflateRaw as nodeDeflate, nodeInflateRaw as nodeInflate, ZLIB_STRATEGY as constants } from '../../test-support/node-zlib';
import { describe, expect, it } from 'vitest';
import { deflateRawSync, inflateRawSync } from './deflate-lite';

const enc = new TextEncoder();

function lcg(seed: number): () => number {
  let s = seed >>> 0;
  return () => {
    s = (Math.imul(s, 1664525) + 1013904223) >>> 0;
    return s;
  };
}

function randomBytes(length: number, seed = 1): Uint8Array {
  const next = lcg(seed);
  return Uint8Array.from({ length }, () => next() >>> 24);
}

const SPEC_LIKE = enc.encode(
  JSON.stringify({
    elements: Array.from({ length: 60 }, (_, i) => ({
      kind: 'shape', preset: 'rect', x: i * 3, y: i, w: 120, h: 40, fill: '#2563EB', text: '박스',
    })),
  }),
);

const SAMPLES: Array<[string, Uint8Array]> = [
  ['empty', new Uint8Array(0)],
  ['one byte', Uint8Array.of(7)],
  ['short text', enc.encode('hello')],
  ['repeated json', SPEC_LIKE],
  ['long run', new Uint8Array(70000).fill(65)],
  ['incompressible', randomBytes(5000)],
  ['mixed', Uint8Array.from([...randomBytes(300, 3), ...new Uint8Array(500).fill(9), ...enc.encode('가나다라마바사'.repeat(80))])],
];

describe('deflate-lite', () => {
  it.each(SAMPLES)('round-trips %s through itself', (_name, data) => {
    expect(inflateRawSync(deflateRawSync(data), 1 << 20)).toEqual(data);
  });

  it.each(SAMPLES)('emits a stream real zlib can inflate: %s', (_name, data) => {
    const inflated = nodeInflate(deflateRawSync(data));
    expect(inflated).toEqual(data);
  });

  it.each(SAMPLES)('reads zlib streams of every block kind: %s', (_name, data) => {
    const variants = [
      nodeDeflate(data, { level: 0 }), // stored
      nodeDeflate(data, { level: 6, strategy: constants.Z_FIXED }), // fixed
      nodeDeflate(data, { level: 9 }), // dynamic
      nodeDeflate(data, { level: 1, strategy: constants.Z_HUFFMAN_ONLY }),
    ];
    for (const packed of variants) {
      expect(inflateRawSync(packed, 1 << 20)).toEqual(data);
    }
  });

  it('actually compresses repetitive spec-like json', () => {
    expect(deflateRawSync(SPEC_LIKE).length).toBeLessThan(SPEC_LIKE.length / 4);
  });

  it('never grows incompressible input by more than the stored-block overhead', () => {
    const data = randomBytes(5000);
    expect(deflateRawSync(data).length).toBeLessThanOrEqual(data.length + 5);
  });

  it('returns null for truncated, corrupt and empty streams instead of throwing', () => {
    const good = deflateRawSync(SPEC_LIKE);
    expect(inflateRawSync(good.subarray(0, good.length - 3), 1 << 20)).toBeNull();
    expect(inflateRawSync(new Uint8Array(0), 1 << 20)).toBeNull();
    expect(inflateRawSync(Uint8Array.of(0x07), 1 << 20)).toBeNull(); // reserved block type 3
    expect(inflateRawSync(Uint8Array.of(0x01, 0x05, 0x00, 0x00, 0x00), 1 << 20)).toBeNull(); // bad LEN/NLEN
    for (let seed = 1; seed <= 40; seed += 1) {
      const result = inflateRawSync(randomBytes(64, seed), 4096);
      expect(result === null || result instanceof Uint8Array).toBe(true);
    }
  });

  it('enforces the output limit (decompression bomb)', () => {
    const bomb = nodeDeflate(new Uint8Array(8 * 1024 * 1024), { level: 9 });
    expect(bomb.length).toBeLessThan(20000);
    expect(inflateRawSync(bomb, 262144)).toBeNull();
    expect(inflateRawSync(bomb, 9 * 1024 * 1024)?.length).toBe(8 * 1024 * 1024);
  });

  it('survives corrupted back-references without throwing', () => {
    const packed = nodeDeflate(enc.encode('abcdefabcdef'), { strategy: constants.Z_FIXED });
    const corrupt = Uint8Array.from(packed);
    corrupt[1] ^= 0xff;
    const result = inflateRawSync(corrupt, 1 << 16);
    expect(result === null || result instanceof Uint8Array).toBe(true);
  });
});
