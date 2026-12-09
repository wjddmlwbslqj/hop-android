import { describe, expect, it } from 'vitest';
import { childElements, findDescendants, parseXml } from '../../core/docx/xml';
import { readZipEntries } from '../../core/docx/zip';
import { createBlankDeck, createImageElement, createShapeElement, createTableElement, createTextElement, type PresentationDeck, type SlideElement } from '../model/slide-model';
import { getSlideTheme } from '../model/themes';
import { TABLE_FONT_SIZE } from '../ui/slide-table-layout';
import { prepareImagePart, sniffImage } from './pptx-media';
import { readPptxBytes } from './pptx-read';
import { writePptxWithReport, type PptxWriteOptions } from './pptx-write';

const decoder = new TextDecoder();
const THEME = getSlideTheme('clean');
const b64 = (bytes: number[]): string => btoa(String.fromCharCode(...bytes));
const PNG_BYTES = Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0));
const GIF = `data:image/gif;base64,${b64([...'GIF89a'].map((c) => c.charCodeAt(0)).concat([1, 0, 1, 0, 0, 0, 0, 0x3b]))}`;
const JPEG = `data:image/jpeg;base64,${b64([0xff, 0xd8, 0xff, 0xe0, 0, 0x10, 0x4a, 0x46, 0x49, 0x46, 0, 1])}`;
const BMP = `data:image/bmp;base64,${b64([0x42, 0x4d, ...new Array(30).fill(0)])}`;
const WEBP = `data:image/webp;base64,${b64([...'RIFF'].map((c) => c.charCodeAt(0)).concat([0, 0, 0, 0], [...'WEBPVP8 '].map((c) => c.charCodeAt(0)), [0, 0, 0, 0]))}`;
const SVG_TEXT = '<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"><rect width="10" height="10" fill="red"/></svg>';
const SVG_BASE64 = `data:image/svg+xml;base64,${btoa(SVG_TEXT)}`;
const SVG_PERCENT = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(SVG_TEXT)}`;

function deckWith(elements: SlideElement[]): PresentationDeck {
  const deck = createBlankDeck('en');
  deck.slides[0].elements = elements.map((el, i) => ({ ...el, zIndex: i + 1 }));
  return deck;
}

async function write(deck: PresentationDeck, options: PptxWriteOptions = {}) {
  const { bytes, report } = await writePptxWithReport(deck, options);
  const entries = await readZipEntries(bytes);
  const text = (name: string): string => decoder.decode(entries.get(name));
  return { bytes, report, entries, text };
}

const image = (dataUrl: string, extra: Partial<Parameters<typeof createImageElement>[2]> = {}) => createImageElement(dataUrl, 'image/png', { w: 100, h: 80, ...extra });
const fakeRasterizer = (png: number[] = PNG_BYTES): NonNullable<PptxWriteOptions['rasterizeImage']> => async () => Uint8Array.from(png);

describe('presProps / viewProps use the schema root elements (pptx-01)', () => {
  it('writes p:presentationPr and p:viewPr, in the presentationml namespace', async () => {
    const { text } = await write(deckWith([]));
    const pres = parseXml(text('ppt/presProps.xml'));
    const view = parseXml(text('ppt/viewProps.xml'));
    expect(pres.local).toBe('presentationPr');
    expect(view.local).toBe('viewPr');
    expect(pres.name).toBe('p:presentationPr');
    expect(view.name).toBe('p:viewPr');
    expect(pres.attrs['xmlns:p']).toBe('http://schemas.openxmlformats.org/presentationml/2006/main');
  });
});

describe('every image kind is stored with a content type (pptx-02)', () => {
  const cases: Array<[string, string, string, string]> = [
    ['gif', GIF, 'gif', 'image/gif'],
    ['jpeg', JPEG, 'jpeg', 'image/jpeg'],
    ['bmp', BMP, 'bmp', 'image/bmp'],
    ['webp', WEBP, 'webp', 'image/webp'],
    ['png', `data:image/png;base64,${b64(PNG_BYTES)}`, 'png', 'image/png'],
  ];
  for (const [label, dataUrl, ext, contentType] of cases) {
    it(`stores a ${label} picture as .${ext} with a matching Default content type`, async () => {
      const { entries, text, report } = await write(deckWith([image(dataUrl)]));
      expect([...entries.keys()].filter((name) => name.startsWith('ppt/media/'))).toEqual([`ppt/media/image1.${ext}`]);
      expect(text('[Content_Types].xml')).toContain(`<Default Extension="${ext}" ContentType="${contentType}"/>`);
      expect(report.skippedImages).toBe(0);
    });
  }

  it('decides the extension by the bytes, so a PNG labelled image/gif is still a .png', async () => {
    const mislabelled = `data:image/gif;base64,${b64(PNG_BYTES)}`;
    const { entries } = await write(deckWith([image(mislabelled)]));
    expect(entries.has('ppt/media/image1.png')).toBe(true);
  });

  it('never stores SVG bytes as .png: a rasterizer turns SVG into a real PNG (base64 and percent-encoded)', async () => {
    for (const svg of [SVG_BASE64, SVG_PERCENT]) {
      const seen: Array<{ mime: string; text: string }> = [];
      const { entries, text } = await write(deckWith([image(svg)]), {
        rasterizeImage: async (source, widthPx, heightPx) => {
          seen.push({ mime: source.mime, text: decoder.decode(source.bytes) });
          expect(widthPx).toBeGreaterThan(0);
          expect(heightPx).toBeGreaterThan(0);
          return Uint8Array.from(PNG_BYTES);
        },
      });
      expect(seen).toEqual([{ mime: 'image/svg+xml', text: SVG_TEXT }]);
      const media = [...entries.keys()].filter((name) => name.startsWith('ppt/media/'));
      expect(media).toEqual(['ppt/media/image1.png']);
      expect(sniffImage(entries.get(media[0])!)).toBe('png');
      expect(text('[Content_Types].xml')).toContain('Extension="png"');
    }
  });

  it('leaves out (and reports) a picture that can not be stored faithfully instead of writing SVG bytes under a PNG name', async () => {
    const { entries, report, text } = await write(deckWith([image(SVG_BASE64), createTextElement({ text: 'kept' })]), { rasterizeImage: async () => null });
    expect([...entries.keys()].some((name) => name.startsWith('ppt/media/'))).toBe(false);
    expect(report.skippedImages).toBe(1);
    expect(text('ppt/slides/slide1.xml')).toContain('kept');
    expect(text('ppt/slides/slide1.xml')).not.toContain('<p:pic>');
  });

  it('hands bytes it does not recognise to the rasterizer, and drops what cannot be turned into a PNG or decoded', async () => {
    const notImage = `data:text/plain;base64,${btoa('hello world')}`;
    expect(await prepareImagePart(notImage, { widthPx: 10, heightPx: 10 }, fakeRasterizer())).toMatchObject({ ext: 'png' });
    expect(await prepareImagePart(notImage, { widthPx: 10, heightPx: 10 }, undefined)).toBeNull();
    expect(await prepareImagePart(notImage, { widthPx: 10, heightPx: 10 }, async () => Uint8Array.from([1, 2, 3]))).toBeNull();
    expect(await prepareImagePart('not a data url', { widthPx: 10, heightPx: 10 }, fakeRasterizer())).toBeNull();
    expect(await prepareImagePart('data:image/png;base64,@@@@', { widthPx: 10, heightPx: 10 }, fakeRasterizer())).toBeNull();
  });

  it('stores the same picture once, however often it is used', async () => {
    const dataUrl = `data:image/png;base64,${b64(PNG_BYTES)}`;
    const { entries, text } = await write(deckWith([image(dataUrl), image(dataUrl, { x: 300 }), image(dataUrl, { x: 500 })]));
    expect([...entries.keys()].filter((name) => name.startsWith('ppt/media/'))).toHaveLength(1);
    expect(text('ppt/slides/_rels/slide1.xml.rels').match(/relationships\/image"/g)).toHaveLength(1);
    expect(text('ppt/slides/slide1.xml').match(/<p:pic>/g)).toHaveLength(3);
  });
});

describe('alt text lives in p:cNvPr@descr (pptx-06)', () => {
  it('writes the alt text as descr and keeps the name as the name', async () => {
    const { text } = await write(deckWith([image(GIF, { name: 'Logo', alt: 'A "quoted" <alt> & more' })]));
    const pic = findDescendants(parseXml(text('ppt/slides/slide1.xml')), 'pic')[0];
    const cNvPr = findDescendants(pic, 'cNvPr')[0];
    expect(cNvPr.attrs.name).toBe('Logo');
    expect(cNvPr.attrs.descr).toBe('A "quoted" <alt> & more');
  });

  it('omits descr when there is no alt text, and reads the alt text back', async () => {
    const { text, bytes } = await write(deckWith([image(GIF), image(GIF, { alt: 'Chart of sales' })]));
    expect(text('ppt/slides/slide1.xml').match(/descr="/g)).toHaveLength(1);
    const restored = await readPptxBytes(bytes, 'a.pptx');
    expect(restored.slides[0].elements.map((el) => (el.kind === 'image' ? el.alt : 'x'))).toEqual([undefined, 'Chart of sales']);
  });
});

describe('run sizes stay inside ST_TextFontSize (pptx-07)', () => {
  const sizeOf = (fontSize: number | undefined, extra: Partial<Parameters<typeof createTextElement>[0]> = {}) =>
    createTextElement({ ...extra, paragraphs: [{ runs: [{ text: 'x', fontSize }] }] });

  it('clamps to 100..400000 hundredths of a point and never writes NaN', async () => {
    const sizes = [0, 0.5, -3, 9999, Number.NaN, Number.POSITIVE_INFINITY, undefined, 12.34];
    const { text } = await write(deckWith(sizes.map((size) => sizeOf(size))));
    const values = [...text('ppt/slides/slide1.xml').matchAll(/<a:rPr [^>]*?sz="([^"]+)"/g)].map((match) => match[1]);
    // a size that is not a finite number is the default 16 pt, never NaN / Infinity in the file
    expect(values).toEqual(['100', '100', '100', '400000', '1600', '1600', '1600', '1234']);
    expect(values.every((value) => Number(value) >= 100 && Number(value) <= 400000)).toBe(true);
  });

  it('clamps the sizes of shape text too', async () => {
    const shape = createShapeElement('rect', THEME, { paragraphs: [{ runs: [{ text: 's', fontSize: 1e9 }] }] });
    const { text } = await write(deckWith([shape]));
    expect(text('ppt/slides/slide1.xml')).toContain('sz="400000"');
  });
});

describe('tables are always well formed (pptx-08)', () => {
  const tableXml = async (el: SlideElement) => parseXml((await write(deckWith([el]))).text('ppt/slides/slide1.xml'));

  it('pads ragged rows so every row has one cell per grid column', async () => {
    const table = createTableElement([['a', 'b', 'c'], ['d']], THEME, {});
    table.rows[1].cells = [{ text: 'd' }];
    const root = await tableXml(table);
    const cols = findDescendants(root, 'gridCol').length;
    expect(cols).toBe(3);
    for (const tr of findDescendants(root, 'tr')) expect(childElements(tr, 'tc')).toHaveLength(cols);
  });

  it('writes at least one row and one column for an empty table', async () => {
    const table = createTableElement([['x']], THEME, {});
    table.rows = [];
    table.colWidths = [];
    const root = await tableXml(table);
    expect(findDescendants(root, 'tr')).toHaveLength(1);
    expect(findDescendants(root, 'gridCol')).toHaveLength(1);
    expect(findDescendants(root, 'tc')).toHaveLength(1);
  });

  it('splits cell text at line breaks into paragraphs and keeps tabs', async () => {
    const table = createTableElement([['first\nsecond\r\nthird\tTabbed']], THEME, {});
    const cell = findDescendants(await tableXml(table), 'tc')[0];
    const texts = findDescendants(cell, 'p').map((p) => findDescendants(p, 't').map((t) => (t.children as string[]).join('')).join(''));
    expect(texts).toEqual(['first', 'second', 'third\tTabbed']);
  });

  it('sizes cell text like the editor draws it and keeps the header / banding flags', async () => {
    const table = createTableElement([['h'], ['v']], THEME, { headerRow: false, stripedRows: true });
    const { text } = await write(deckWith([table]));
    expect(text('ppt/slides/slide1.xml')).toContain(`sz="${TABLE_FONT_SIZE * 100}"`);
    expect(text('ppt/slides/slide1.xml')).toContain('<a:tblPr firstRow="0" bandRow="1"/>');
  });
});

describe('line breaks inside text runs (pptx-08)', () => {
  it('writes an LF inside a run as a:br, and reads the same run back as one run', async () => {
    const el = createTextElement({ paragraphs: [{ runs: [{ text: 'one\ntwo\n\nfour', fontSize: 20 }] }] });
    const { text, bytes } = await write(deckWith([el]));
    expect(text('ppt/slides/slide1.xml').match(/<a:br>/g)).toHaveLength(3);
    expect(text('ppt/slides/slide1.xml')).not.toMatch(/<a:t>[^<]*\n[^<]*<\/a:t>/);
    const back = (await readPptxBytes(bytes, 'a.pptx')).slides[0].elements[0];
    expect(back.kind === 'text' && back.paragraphs[0].runs.map((run) => run.text)).toEqual(['one\ntwo\n\nfour']);
  });
});
