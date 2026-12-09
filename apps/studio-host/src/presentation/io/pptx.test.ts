import { describe, expect, it } from 'vitest';
import { childElements, parseXml } from '../../core/docx/xml';
import { isZipBytes, readZipEntries } from '../../core/docx/zip';
import { createSampleDeck } from '../model/sample-decks';
import { createImageElement, createTextElement, setDeckAspect } from '../model/slide-model';
import { isLegacyPptOleBytes, isPptxZipBytes } from './presentation-files';
import { readLegacyPptBytes } from './ppt-legacy-read';
import { readPptxBytes } from './pptx-read';
import { writePptxBytes } from './pptx-write';

const PNG_1X1_DATA_URL =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

function buildSyntheticLegacyPpt(slidesText: Array<{ title: string; body: string }>): Uint8Array {
  const sectorSize = 512;
  const encUtf16 = (s: string) => {
    const out = new Uint8Array(s.length * 2);
    for (let i = 0; i < s.length; i += 1) {
      out[i * 2] = s.charCodeAt(i) & 0xff;
      out[i * 2 + 1] = (s.charCodeAt(i) >> 8) & 0xff;
    }
    return out;
  };
  const makeRec = (verInst: number, recType: number, payload: Uint8Array) => {
    const out = new Uint8Array(8 + payload.length);
    const dv = new DataView(out.buffer);
    dv.setUint16(0, verInst, true);
    dv.setUint16(2, recType, true);
    dv.setUint32(4, payload.length, true);
    out.set(payload, 8);
    return out;
  };
  const concat = (chunks: Uint8Array[]) => {
    const total = chunks.reduce((s, c) => s + c.length, 0);
    const out = new Uint8Array(total);
    let pos = 0;
    for (const c of chunks) { out.set(c, pos); pos += c.length; }
    return out;
  };

  const slideChunks = slidesText.map(({ title, body }) => {
    const tAtom = makeRec(0x0000, 0x0fa0, encUtf16(title));
    const bAtom = makeRec(0x0000, 0x0fa8, new TextEncoder().encode(body));
    return makeRec(0x000f, 0x03ee, concat([tAtom, bAtom]));
  });
  const docStreamRaw = makeRec(0x000f, 0x03e8, concat(slideChunks));
  const streamSectors = Math.max(9, Math.ceil(docStreamRaw.length / sectorSize));
  const paddedStream = new Uint8Array(streamSectors * sectorSize);
  paddedStream.set(docStreamRaw, 0);

  // Layout: header (sec -1), sec 0 = FAT, sec 1 = Dir, sec 2..(2+streamSectors-1) = PowerPoint Document stream
  const totalSectors = 2 + streamSectors;
  const image = new Uint8Array((1 + totalSectors) * sectorSize);
  const hdr = new DataView(image.buffer, 0, sectorSize);
  image.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0);
  hdr.setUint16(24, 0x003e, true);
  hdr.setUint16(26, 0x0003, true);
  hdr.setUint16(28, 0xfffe, true);
  hdr.setUint16(30, 9, true); // 512
  hdr.setUint16(32, 6, true); // 64
  hdr.setInt32(44, 1, true); // num FAT sectors
  hdr.setInt32(48, 1, true); // dir start sector
  hdr.setUint32(56, 4096, true);
  hdr.setInt32(60, -2, true); // no minifat
  hdr.setInt32(68, -2, true); // no difat chain
  for (let i = 0; i < 109; i += 1) hdr.setInt32(76 + i * 4, i === 0 ? 0 : -1, true);

  const fatOff = 1 * sectorSize; // sector 0
  const fatView = new DataView(image.buffer, fatOff, sectorSize);
  for (let i = 0; i < 128; i += 1) fatView.setUint32(i * 4, 0xffffffff, true);
  fatView.setUint32(0 * 4, 0xfffffffd, true); // FATSECT
  fatView.setUint32(1 * 4, 0xfffffffe, true); // Dir chain end
  for (let s = 2; s < 2 + streamSectors; s += 1) {
    fatView.setUint32(s * 4, s + 1 < 2 + streamSectors ? s + 1 : 0xfffffffe, true);
  }

  const dirOff = 2 * sectorSize; // sector 1
  const dirView = new DataView(image.buffer, dirOff, sectorSize);
  const rootName = encUtf16('Root Entry\0');
  image.set(rootName, dirOff);
  dirView.setUint16(64, rootName.length, true);
  image[dirOff + 66] = 5;
  dirView.setInt32(116, -2, true);

  const e2 = dirOff + 128;
  const e2View = 128;
  const pptName = encUtf16('PowerPoint Document\0');
  image.set(pptName, e2);
  dirView.setUint16(e2View + 64, pptName.length, true);
  image[e2 + 66] = 2; // stream
  dirView.setInt32(e2View + 116, 2, true); // start sector 2
  dirView.setUint32(e2View + 120, docStreamRaw.length, true);

  image.set(paddedStream, 3 * sectorSize);
  return image;
}

describe('Strict ECMA-376 PPTX & legacy PPT codecs', () => {
  it('writes strict OOXML PPTX archives with valid OPC structure, DOS dates, and full round-trip fidelity', async () => {
    const deck = createSampleDeck('pitch', 'ko');
    deck.slides[0].elements.push(createImageElement(PNG_1X1_DATA_URL, 'image/png', { x: 700, y: 360, w: 140, h: 90, zIndex: 8, alt: 'Badge' }));
    deck.slides[0].elements.push(createTextElement({ x: 80, y: 450, w: 400, h: 40, text: 'Bullet Item & <Tag>', bullet: 'bullet', zIndex: 9 }));

    const pptxBytes = await writePptxBytes(deck);
    expect(isZipBytes(pptxBytes)).toBe(true);
    expect(await isPptxZipBytes(pptxBytes)).toBe(true);

    // Local header DOS modDate at offset 12..13 must be >= 1980 (year bits != 0 -> 0x5421 for 2022-01-01)
    expect(pptxBytes[12]).toBe(0x21);
    expect(pptxBytes[13]).toBe(0x54);

    const entries = await readZipEntries(pptxBytes);
    for (const part of [
      '[Content_Types].xml',
      '_rels/.rels',
      'docProps/core.xml',
      'docProps/app.xml',
      'ppt/presentation.xml',
      'ppt/_rels/presentation.xml.rels',
      'ppt/presProps.xml',
      'ppt/viewProps.xml',
      'ppt/tableStyles.xml',
      'ppt/theme/theme1.xml',
      'ppt/slideMasters/slideMaster1.xml',
      'ppt/slideLayouts/slideLayout1.xml',
      'ppt/slides/slide1.xml',
      'ppt/slides/_rels/slide1.xml.rels',
      'ppt/charts/chart1.xml',
      'ppt/notesMasters/notesMaster1.xml',
      'ppt/notesSlides/notesSlide1.xml',
      'ppt/media/image1.png',
    ]) {
      expect(entries.has(part), `missing ${part}`).toBe(true);
    }

    const presRoot = parseXml(new TextDecoder().decode(entries.get('ppt/presentation.xml')!));
    expect(childElements(presRoot).map((c) => c.local)).toEqual([
      'sldMasterIdLst',
      'notesMasterIdLst',
      'sldIdLst',
      'sldSz',
      'notesSz',
      'defaultTextStyle',
      // the HOP marker (theme identity) is the schema's last child, so other readers ignore it
      'extLst',
    ]);
    const sldIds = childElements(presRoot.children.find((c) => typeof c !== 'string' && c.local === 'sldIdLst') as never, 'sldId');
    expect(sldIds.every((n) => Number(n.attrs.id) >= 256)).toBe(true);

    const slide1Root = parseXml(new TextDecoder().decode(entries.get('ppt/slides/slide1.xml')!));
    expect(childElements(slide1Root).map((c) => c.local)).toEqual(['cSld', 'clrMapOvr', 'transition', 'extLst']);

    // Re-read exported PPTX and verify round-trip of slides, chart, table, image, transition & notes
    const restored = await readPptxBytes(pptxBytes, 'pitch.pptx');
    expect(restored.aspectRatio).toBe('16:9');
    expect(restored.slides).toHaveLength(deck.slides.length);
    expect(restored.slides[0].notes).toContain('핵심 제품 비전');
    expect(restored.slides[0].elements.some((e) => e.kind === 'image')).toBe(true);
    expect(restored.slides[1].transition).toBe('push');
    expect(restored.slides[1].elements.some((e) => e.kind === 'chart' && e.series.length === 2)).toBe(true);
    expect(restored.slides[2].elements.some((e) => e.kind === 'table' && e.rows.length === 4)).toBe(true);

    // Check 4:3 screen dimensions
    setDeckAspect(restored, '4:3');
    const bytes43 = await writePptxBytes(restored);
    const restored43 = await readPptxBytes(bytes43, 'pitch43.pptx');
    expect(restored43.aspectRatio).toBe('4:3');
    expect(restored43.slideWidthPt).toBe(720);
  });

  it('imports legacy OLE2 .ppt binary presentations cleanly and ignores non-PPT OLE2 archives', async () => {
    const pptBytes = buildSyntheticLegacyPpt([
      { title: '한글 발표 제목', body: 'First slide bullet' },
      { title: '두 번째 슬라이드', body: 'Quarter 4 summary' },
    ]);
    expect(isLegacyPptOleBytes(pptBytes)).toBe(true);
    expect(isLegacyPptOleBytes(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]))).toBe(false);

    const imported = readLegacyPptBytes(pptBytes, 'legacy-deck.ppt');
    expect(imported.title).toBe('legacy-deck.pptx');
    expect(imported.slides).toHaveLength(2);
    expect(JSON.stringify(imported.slides[0])).toContain('한글 발표 제목');
    expect(JSON.stringify(imported.slides[1])).toContain('Quarter 4 summary');

    // Converted legacy deck re-exports cleanly to standard PPTX
    const converted = await writePptxBytes(imported);
    expect(await isPptxZipBytes(converted)).toBe(true);
  });
});
