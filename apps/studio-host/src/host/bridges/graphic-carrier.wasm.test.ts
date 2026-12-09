/**
 * D5 evidence: the re-edit spec of a chart / diagram picture survives HWPX, HWP and HOP-DOCX
 * export -> reload with the REAL rhwp engine. The carrier is the picture description (alt text).
 */
import { CommandHistory } from '@upstream/engine/history';
import { SnapshotCommand } from '@upstream/engine/command';
import { HwpDocument } from '@wasm/rhwp.js';
import { beforeAll, describe, expect, it } from 'vitest';
import type { DocumentInfo } from '@/upstream/core';
import { exportWasmToDocx, loadDocxIntoWasm, parseDocxBytes } from '../../core/docx';
import { createBlankDocument, createBridgeLike, loadRhwp, makePng } from '../../test-support/real-rhwp';
import {
  createHistoryInputHandler,
  createRealDocBridge,
  listPictures,
  paragraphTexts,
  type HistoryClasses,
} from '../../test-support/real-doc-bridge';
import {
  decodeGraphicSpec,
  encodeGraphicSpec,
  MAX_CARRIER_CHARS,
  stripGraphicCarrier,
  type GraphicSpec,
} from '../graphic-spec/graphic-spec-codec';
import { insertPngAtCursor } from './doc-image-insert';

const classes = { CommandHistory, SnapshotCommand } as unknown as HistoryClasses;

function lcg(seed: number): () => number {
  let s = seed >>> 0;
  return () => {
    s = (Math.imul(s, 1664525) + 1013904223) >>> 0;
    return s;
  };
}

/** A spec whose carrier does not compress away: `chars` pseudo-random hex characters of text. */
function makeSpec(chars: number, kind: GraphicSpec['kind'] = 'diagram'): GraphicSpec {
  const next = lcg(7);
  let text = '';
  while (text.length < chars) text += (next() >>> 0).toString(16).padStart(8, '0');
  return {
    v: 1,
    kind,
    canvas: { w: 960, h: 540, ratio: '16:9' },
    createdBy: 'hop',
    elements: [
      { kind: 'shape', id: 's1', preset: 'roundRect', x: 10, y: 20, w: 200, h: 80, text: '프로세스 \u{1F4C8} "quote" <tag> & more\nline2' },
      { kind: 'text', id: 't1', x: 0, y: 0, w: 100, h: 20, text: text.slice(0, chars) },
    ],
  };
}

function insertWithSpec(spec: GraphicSpec, options: { format?: string; text?: string; offset?: number } = {}) {
  const doc = createBlankDocument();
  const bridge = createRealDocBridge(doc);
  if (options.text) bridge.insertText(0, 0, 0, options.text);
  const handler = createHistoryInputHandler(classes, bridge, {
    cursor: { sectionIndex: 0, paragraphIndex: 0, charOffset: options.offset ?? 0 },
  });
  const result = insertPngAtCursor(
    { wasm: bridge, getInputHandler: () => handler as never, getDocumentFormat: () => options.format },
    { png: makePng(16, 8), widthPx: 400, heightPx: 200, spec, altText: 'Quarterly flow' },
  );
  if (!result.ok) throw new Error(`insert failed: ${result.reason}`);
  return { doc, bridge, handler, picture: result.picture, specCarried: result.specCarried };
}

function descriptionsOf(doc: HwpDocument): string[] {
  const bridge = createRealDocBridge(doc);
  return listPictures(bridge).map((p) => String((bridge.getPictureProperties(0, p.paraIdx, p.controlIdx) as { description?: string }).description));
}

function collectAlts(node: unknown, out: string[] = []): string[] {
  if (Array.isArray(node)) node.forEach((n) => collectAlts(n, out));
  else if (node && typeof node === 'object') {
    for (const [key, value] of Object.entries(node)) {
      if (key === 'alt' && typeof value === 'string') out.push(value);
      else collectAlts(value, out);
    }
  }
  return out;
}

function makeDocxTarget(doc: HwpDocument) {
  return {
    fileName: 'carrier.docx',
    doc: doc as unknown as Parameters<typeof loadDocxIntoWasm>[0]['doc'],
    createNewDocument() {
      doc.createBlankDocument();
      return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
    },
    getDocumentInfo() {
      return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
    },
    get pageCount() {
      return doc.pageCount();
    },
  };
}

async function exportDocx(doc: HwpDocument): Promise<Uint8Array> {
  const bridge = { ...createBridgeLike(doc), doc } as unknown as Parameters<typeof exportWasmToDocx>[0];
  return exportWasmToDocx(bridge);
}

describe('graphic spec carrier (picture description) survives save and reload', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('is stored with a readable first line and a decodable carrier right after insert', () => {
    const spec = makeSpec(600);
    const { doc, specCarried } = insertWithSpec(spec);
    expect(specCarried).toBe(true);
    const [description] = descriptionsOf(doc);
    expect(description!.split('\n')[0]).toBe('Quarterly flow');
    expect(stripGraphicCarrier(description!)).toBe('Quarterly flow');
    expect(decodeGraphicSpec(description)).toEqual(spec);
  });

  it.each([
    ['HWPX', (doc: HwpDocument) => doc.exportHwpx()],
    ['HWP', (doc: HwpDocument) => doc.exportHwp()],
  ])('%s export -> parse keeps the spec byte for byte', (_name, exporter) => {
    const spec = makeSpec(2000, 'chart');
    const { doc } = insertWithSpec(spec);
    const reloaded = new HwpDocument(exporter(doc));
    const descriptions = descriptionsOf(reloaded);
    expect(descriptions).toHaveLength(1);
    expect(descriptions[0]!.split('\n')[0]).toBe('Quarterly flow');
    expect(decodeGraphicSpec(descriptions[0])).toEqual(spec);
  });

  it.each([
    ['HWPX', (doc: HwpDocument) => doc.exportHwpx()],
    ['HWP', (doc: HwpDocument) => doc.exportHwp()],
  ])('%s keeps a spec near the carrier cap', (_name, exporter) => {
    // pick the largest random payload that still fits the cap
    let spec = makeSpec(40000);
    let carrier = encodeGraphicSpec(spec, 'Quarterly flow');
    for (let chars = 40000; chars > 1000 && carrier === null; chars -= 2000) {
      spec = makeSpec(chars);
      carrier = encodeGraphicSpec(spec, 'Quarterly flow');
    }
    expect(carrier).not.toBeNull();
    expect(carrier!.length).toBeGreaterThan(MAX_CARRIER_CHARS * 0.5);
    expect(carrier!.length).toBeLessThanOrEqual(MAX_CARRIER_CHARS + 20);
    const { doc, specCarried } = insertWithSpec(spec);
    expect(specCarried).toBe(true);
    const reloaded = new HwpDocument(exporter(doc));
    expect(decodeGraphicSpec(descriptionsOf(reloaded)[0])).toEqual(spec);
  });

  it('a spec above the cap is refused up front and the picture still carries its alt text', () => {
    const spec = makeSpec(120000);
    const { doc, specCarried } = insertWithSpec(spec);
    expect(specCarried).toBe(false);
    expect(descriptionsOf(doc)).toEqual(['Quarterly flow']);
  });

  it('HOP DOCX export writes the carrier to wp:docPr@descr and the parser/importer read it back', async () => {
    const spec = makeSpec(2000);
    const { doc } = insertWithSpec(spec, { format: 'docx', text: 'Hello world', offset: 5 });
    const docxBytes = await exportDocx(doc);

    const ir = await parseDocxBytes(docxBytes);
    const alts = collectAlts(ir);
    expect(alts).toHaveLength(1);
    expect(alts[0]!.split('\n')[0]).toBe('Quarterly flow');
    expect(decodeGraphicSpec(alts[0])).toEqual(spec);

    const fresh = createBlankDocument();
    await loadDocxIntoWasm(makeDocxTarget(fresh), docxBytes, 'carrier.docx');
    const descriptions = descriptionsOf(fresh);
    expect(descriptions).toHaveLength(1);
    expect(decodeGraphicSpec(descriptions[0])).toEqual(spec);
    // own-paragraph placement: text and picture are separate paragraphs after the DOCX round trip
    expect(paragraphTexts(createRealDocBridge(fresh)).filter((t) => t.length > 0)).toEqual(['Hello', ' world']);
    const pictureParas = listPictures(createRealDocBridge(fresh)).map((p) => p.paraIdx);
    expect(pictureParas).toHaveLength(1);
    expect(paragraphTexts(createRealDocBridge(fresh))[pictureParas[0]!]).toBe('');
  });

  it('DOCX descr with quotes, angle brackets, ampersands, newlines and non-BMP text is escaped correctly', async () => {
    const doc = createBlankDocument();
    const nasty = 'Chart "A" <b> & \'c\'\n둘째 줄 \u{1F4C8}\ttab';
    doc.insertPicture(0, 0, 0, '[]', makePng(8, 8), 7500, 7500, 8, 8, 'png', nasty);
    const docxBytes = await exportDocx(doc);
    const alts = collectAlts(await parseDocxBytes(docxBytes));
    expect(alts).toEqual([nasty]);
  });

  it('a picture without a description gets no invented alt text (docx-06: never the media file name)', async () => {
    const doc = createBlankDocument();
    doc.insertPicture(0, 0, 0, '[]', makePng(8, 8), 7500, 7500, 8, 8, 'png', '');
    const alts = collectAlts(await parseDocxBytes(await exportDocx(doc)));
    expect(alts).toEqual(['']);
  });
});
