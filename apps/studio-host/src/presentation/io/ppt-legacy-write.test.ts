import { describe, expect, it } from 'vitest';
import { findOleStream, parseOleDirectory } from '../../core/ole2';
import { readLegacyPptBytes } from './ppt-legacy-read';
import { writeLegacyPptBytes } from './ppt-legacy-write';
import { legacyConversionDeck } from './ppt-legacy-fixture';

function slideTexts(bytes: Uint8Array): string[][] {
  const deck = readLegacyPptBytes(bytes, 'sample.ppt');
  return deck.slides.map((s) =>
    s.elements.flatMap((el) => (el.kind === 'text' ? el.paragraphs.map((p) => p.runs.map((r) => r.text).join('')) : [])));
}

function maxPersistIdAndSeed(bytes: Uint8Array): { maxId: number; seed: number } {
  const ctx = parseOleDirectory(bytes)!;
  const user = findOleStream(ctx, 'Current User')!;
  const doc = findOleStream(ctx, 'PowerPoint Document')!;
  const view = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);
  const editAt = view(user).getUint32(8 + 8, true);
  const dv = view(doc);
  expect(dv.getUint16(editAt + 2, true)).toBe(0x0ff5);
  const dirAt = dv.getUint32(editAt + 8 + 12, true);
  const seed = dv.getUint32(editAt + 8 + 20, true);
  expect(dv.getUint16(dirAt + 2, true)).toBe(0x1772);
  const end = dirAt + 8 + dv.getUint32(dirAt + 4, true);
  let maxId = 0;
  for (let at = dirAt + 8; at < end;) {
    const entry = dv.getUint32(at, true);
    const first = entry & 0xfffff;
    const count = entry >>> 20;
    maxId = Math.max(maxId, first + count - 1);
    at += 4 + count * 4;
  }
  return { maxId, seed };
}

describe('writeLegacyPptBytes', () => {
  it('sets persistIdSeed above every persist id in the directory (MS-PPT 2.3.3)', () => {
    const { maxId, seed } = maxPersistIdAndSeed(writeLegacyPptBytes(legacyConversionDeck()));
    expect(maxId).toBeGreaterThan(0);
    expect(seed).toBe(maxId + 1);
  });

  it('writes the Current User and PowerPoint Document streams', () => {
    const ctx = parseOleDirectory(writeLegacyPptBytes(legacyConversionDeck()));
    expect(ctx).not.toBeNull();
    expect(findOleStream(ctx!, 'Current User')?.byteLength).toBeGreaterThan(20);
    expect(findOleStream(ctx!, 'PowerPoint Document')?.byteLength).toBeGreaterThan(100);
  });

  it('round-trips slide text through the legacy reader', () => {
    const texts = slideTexts(writeLegacyPptBytes(legacyConversionDeck()));
    expect(texts).toEqual([['분기 보고서', 'First point', 'Second point'], ['Shape text']]);
  });

  it('stores a stream above the mini-stream cutoff in regular sectors', () => {
    const deck = legacyConversionDeck();
    const long = 'x'.repeat(3000);
    deck.slides[0].elements[1] = { ...deck.slides[0].elements[1], kind: 'text', paragraphs: [{ runs: [{ text: long }] }] } as never;
    expect(slideTexts(writeLegacyPptBytes(deck))[0]).toEqual(['분기 보고서', long]);
  });
});
