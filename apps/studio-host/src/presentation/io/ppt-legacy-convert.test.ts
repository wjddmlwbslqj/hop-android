import { describe, expect, it } from 'vitest';
import { writeOle2 } from '../../core/ole2-write';
import { findOleStream, parseOleDirectory } from '../../core/ole2';
import { convertDeckToLegacyPpt, convertLegacyPptToPptx } from './ppt-legacy-convert';
import { legacyConversionDeck } from './ppt-legacy-fixture';
import { legacyImportLosses, pptExportLosses } from './ppt-legacy-notices';
import { readLegacyPptBytes } from './ppt-legacy-read';
import { readPptxWithReport } from './pptx-read';

const keys = (notices: { key: string }[]) => notices.map((n) => n.key);

describe('pptExportLosses', () => {
  it('lists every element kind the .ppt writer cannot store, with counts', () => {
    const deck = legacyConversionDeck();
    deck.slides[0].notes = 'speaker';
    deck.slides[1].transition = 'fade';
    const losses = pptExportLosses(deck);
    expect(losses).toContainEqual({ key: 'hop.pptLegacy.lossPictures', params: { count: 1 } });
    expect(losses).toContainEqual({ key: 'hop.pptLegacy.lossShapes', params: { count: 1 } });
    expect(losses).toContainEqual({ key: 'hop.pptLegacy.lossNotes', params: { count: 1 } });
    expect(losses).toContainEqual({ key: 'hop.pptLegacy.lossTransitions', params: { count: 1 } });
    expect(keys(losses)).toContain('hop.pptLegacy.lossTextFormatting');
    expect(keys(losses)).toContain('hop.pptLegacy.lossTheme');
    expect(keys(losses)).not.toContain('hop.pptLegacy.lossTables');
  });
});

describe('convertDeckToLegacyPpt', () => {
  it('returns .ppt bytes, a .ppt name and the loss notices', () => {
    const result = convertDeckToLegacyPpt(legacyConversionDeck());
    expect(result.fileName).toBe('sample.ppt');
    expect(parseOleDirectory(result.bytes)?.entries.map((e) => e.name)).toContain('PowerPoint Document');
    expect(result.notices.length).toBeGreaterThan(0);
  });
});

describe('convertLegacyPptToPptx', () => {
  it('writes a real .pptx package holding the .ppt slide text', async () => {
    const ppt = convertDeckToLegacyPpt(legacyConversionDeck()).bytes;
    const result = await convertLegacyPptToPptx(ppt, 'old deck.ppt', { rasterizeImage: async () => null });
    expect(result.fileName).toBe('old deck.pptx');
    expect([...result.bytes.subarray(0, 2)]).toEqual([0x50, 0x4b]);
    const { deck } = await readPptxWithReport(result.bytes, result.fileName);
    const text = deck.slides.flatMap((s) => s.elements.flatMap((el) => (el.kind === 'text' ? el.paragraphs.flatMap((p) => p.runs.map((r) => r.text)) : [])));
    expect(deck.slides).toHaveLength(2);
    expect(text).toEqual(expect.arrayContaining(['분기 보고서', 'First point', 'Shape text']));
    expect(keys(result.notices)).toContain('hop.pptLegacy.importTextOnly');
  });

  it('names pictures, notes pages and text-less slides the legacy reader skipped', () => {
    const deck = legacyConversionDeck();
    deck.slides.push({ ...deck.slides[0], id: 'empty', elements: [] });
    const ppt = convertDeckToLegacyPpt(deck).bytes;
    const stream = findOleStream(parseOleDirectory(ppt)!, 'PowerPoint Document')!;
    const withPictures = writeOle2([
      { name: 'PowerPoint Document', data: stream },
      { name: 'Pictures', data: new Uint8Array([1, 2, 3]) },
    ]);
    const losses = legacyImportLosses(withPictures, readLegacyPptBytes(withPictures));
    expect(keys(losses)).toContain('hop.pptLegacy.importPictures');
    expect(losses).toContainEqual({ key: 'hop.pptLegacy.importEmptySlides', params: { count: 1 } });
  });
});
