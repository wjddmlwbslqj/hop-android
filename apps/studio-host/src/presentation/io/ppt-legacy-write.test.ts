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

describe('writeLegacyPptBytes', () => {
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
