/**
 * D5/D6 evidence for the document side canvas on the REAL rhwp engine: a real canvas (40 elements, Korean text) is
 * inserted into HWPX / HWP / HOP-DOCX documents with its carrier, saved, reloaded and revived into an equal canvas;
 * re-editing replaces the picture in place and one document undo restores the previous one.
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
  type HistoryClasses,
} from '../../test-support/real-doc-bridge';
import { insertPngAtCursor } from '../../host/bridges/doc-image-insert';
import {
  readSelectedPictureSpec,
  replacePictureWithPng,
  type PictureSpecDeps,
  type PictureSpecInputHandler,
} from '../../host/bridges/doc-picture-spec';
import { decodeGraphicSpec, stripGraphicCarrier, type GraphicSpec } from '../../host/graphic-spec/graphic-spec-codec';
import { diagramSummary } from './canvas-alt-text';
import { CanvasSession } from './canvas-session';
import { newShape, newTextBox } from './canvas-elements';
import { decideCarrier, deckToGraphicSpec, graphicSpecToDeck } from './canvas-spec';
import type { ShapePreset } from '../model/slide-model';

const classes = { CommandHistory, SnapshotCommand } as unknown as HistoryClasses;
const PRESETS: ShapePreset[] = ['rect', 'roundRect', 'ellipse', 'diamond', 'star5', 'callout', 'rightArrow', 'arrowLine'];
const ALT_LABEL = '도식';

/** A busy canvas: 28 shapes (arrows, callouts, stars...) and 12 text boxes with Korean, quotes and markup characters. */
function busySession(count = 40, seedText = '단계'): CanvasSession {
  const session = CanvasSession.blank('wide');
  for (let i = 0; i < count; i += 1) {
    if (i % 10 < 3) {
      const box = newTextBox(session.size, `${seedText} ${i} "q" <b> & 둘째 줄`);
      session.add(box);
    } else {
      const shape = newShape(PRESETS[i % PRESETS.length]!, session.size);
      session.add(shape);
    }
  }
  return session;
}

function insertCanvas(session: CanvasSession, options: { format?: string } = {}) {
  const doc = createBlankDocument();
  const bridge = createRealDocBridge(doc);
  bridge.insertText(0, 0, 0, '본문 앞');
  const handler = createHistoryInputHandler(classes, bridge, {
    cursor: { sectionIndex: 0, paragraphIndex: 0, charOffset: 3 },
  });
  const spec = session.toSpec();
  const result = insertPngAtCursor(
    { wasm: bridge, getInputHandler: () => handler as never, getDocumentFormat: () => options.format },
    {
      png: makePng(32, 18),
      widthPx: session.size.w,
      heightPx: session.size.h,
      spec,
      altText: diagramSummary(ALT_LABEL, session.elements),
    },
  );
  if (!result.ok) throw new Error(`insert failed: ${result.reason}`);
  return { doc, bridge, handler, spec, picture: result.picture, specCarried: result.specCarried };
}

function descriptionsOf(doc: HwpDocument): string[] {
  const bridge = createRealDocBridge(doc);
  return listPictures(bridge).map((p) => String((bridge.getPictureProperties(0, p.paraIdx, p.controlIdx) as { description?: string }).description));
}

function makeDocxTarget(doc: HwpDocument) {
  return {
    fileName: 'canvas.docx',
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

/** What the user sees of a revived canvas: stacking order, kind, preset, box and words. */
function fingerprint(spec: GraphicSpec): unknown[] {
  const deck = graphicSpecToDeck(spec)!;
  return deckToGraphicSpec(deck).elements;
}

describe('side canvas carrier on the real engine', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('a 40-element canvas fits the carrier and is stored with a readable first line', () => {
    const session = busySession();
    expect(session.elements).toHaveLength(40);
    expect(decideCarrier(session.toSpec(), 'x')).toMatchObject({ carrier: true });
    const { doc, specCarried, spec } = insertCanvas(session);
    expect(specCarried).toBe(true);
    const [description] = descriptionsOf(doc);
    expect(description!.split('\n')[0]).toContain(ALT_LABEL);
    expect(stripGraphicCarrier(description!)).toBe(description!.split('\n')[0]);
    expect(decodeGraphicSpec(description)).toEqual(spec);
  });

  it.each([
    ['HWPX', (doc: HwpDocument) => doc.exportHwpx()],
    ['HWP', (doc: HwpDocument) => doc.exportHwp()],
  ])('%s save -> reload revives the same 40 elements', (_name, exporter) => {
    const session = busySession();
    const { doc, spec } = insertCanvas(session);
    const reloaded = new HwpDocument(exporter(doc));
    const [description] = descriptionsOf(reloaded);
    const revived = decodeGraphicSpec(description);
    expect(revived).toEqual(spec);
    const deck = graphicSpecToDeck(revived!)!;
    expect(deck.slides[0]!.elements).toHaveLength(40);
    // the revived canvas serialises to the very same elements (a second save writes an identical carrier)
    expect(fingerprint(revived!)).toEqual(spec.elements);
  });

  it('HOP DOCX save -> reload keeps the carrier (wp:docPr descr) and the picture on its own paragraph', async () => {
    const session = busySession();
    const { doc, spec } = insertCanvas(session, { format: 'docx' });
    const docxBytes = await exportDocx(doc);

    const alts = collectAlts(await parseDocxBytes(docxBytes));
    expect(alts).toHaveLength(1);
    expect(decodeGraphicSpec(alts[0])).toEqual(spec);

    const fresh = createBlankDocument();
    await loadDocxIntoWasm(makeDocxTarget(fresh), docxBytes, 'canvas.docx');
    const descriptions = descriptionsOf(fresh);
    expect(descriptions).toHaveLength(1);
    const revived = decodeGraphicSpec(descriptions[0]);
    expect(revived).toEqual(spec);
    expect(graphicSpecToDeck(revived!)!.slides[0]!.elements).toHaveLength(40);
    expect(descriptions[0]!.split('\n')[0]).toContain(ALT_LABEL);
  });

  it('a transparent background and the ratio label travel with the spec', () => {
    const session = busySession(3);
    session.setRatio('banner');
    session.setBackground('transparent');
    const { doc } = insertCanvas(session);
    const reloaded = new HwpDocument(doc.exportHwpx());
    const revived = decodeGraphicSpec(descriptionsOf(reloaded)[0])!;
    expect(revived.canvas).toMatchObject({ ratio: '3:1', bg: 'transparent' });
    const deck = graphicSpecToDeck(revived)!;
    expect(deck.slideWidthPt / deck.slideHeightPt).toBeCloseTo(3, 1);
    expect(deck.slides[0]!.bg).toBe('transparent');
  });

  it('inserting is ONE document undo step; redo brings the picture and its spec back', () => {
    const { handler, bridge, spec } = insertCanvas(busySession(6));
    expect(listPictures(bridge)).toHaveLength(1);
    expect(handler.undo()).not.toBeNull();
    expect(listPictures(bridge)).toHaveLength(0);
    expect(handler.redo()).not.toBeNull();
    const [pic] = listPictures(bridge);
    const props = bridge.getPictureProperties(0, pic!.paraIdx, pic!.controlIdx) as { description: string };
    expect(decodeGraphicSpec(props.description)).toEqual(spec);
  });

  it('a canvas whose spec is over the carrier cap inserts the picture without a spec', () => {
    const session = CanvasSession.blank('wide');
    let seed = 1;
    const noise = () => {
      let out = '';
      while (out.length < 200) {
        seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
        out += seed.toString(36);
      }
      return out.slice(0, 200);
    };
    for (let i = 0; i < 200; i += 1) session.add(newTextBox(session.size, noise()));
    expect(decideCarrier(session.toSpec())).toMatchObject({ carrier: false });
    const { doc, specCarried } = insertCanvas(session);
    expect(specCarried).toBe(false);
    expect(descriptionsOf(doc)[0]!.includes('HOP-GRAPHIC')).toBe(false);
    expect(descriptionsOf(doc)[0]).toContain(ALT_LABEL);
  });
});

describe('re-editing a side canvas picture on the real engine', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  function selectedSetup() {
    const session = busySession(12);
    const f = insertCanvas(session);
    const { sec, ppi, ci } = f.picture;
    f.handler.state.selectedPicture = { sec, ppi, ci, type: 'image' };
    const deps: PictureSpecDeps = {
      wasm: f.bridge,
      getInputHandler: () => f.handler as unknown as PictureSpecInputHandler,
    };
    return { ...f, session, deps, position: { sec, ppi, ci } };
  }

  it('the selected picture hands back a canvas that can be opened again', () => {
    const { deps, spec } = selectedSetup();
    const selected = readSelectedPictureSpec(deps);
    expect(selected?.spec).toEqual(spec);
    const reopened = new CanvasSession(graphicSpecToDeck(selected!.spec)!);
    expect(reopened.elements).toHaveLength(12);
    expect(reopened.isDirty()).toBe(false);
  });

  it('changing the canvas and applying replaces the picture in place (one undo restores it)', () => {
    const { deps, position, bridge, handler, spec } = selectedSetup();
    const reopened = new CanvasSession(graphicSpecToDeck(readSelectedPictureSpec(deps)!.spec)!);
    reopened.add(newTextBox(reopened.size, '새 상자'));
    expect(reopened.isDirty()).toBe(true);
    const next = reopened.toSpec();

    const before = listPictures(bridge);
    const result = replacePictureWithPng(deps, position, makePng(32, 18), next);
    expect(result).toMatchObject({ ok: true, specCarried: true });
    const after = listPictures(bridge);
    expect(after).toHaveLength(1);
    expect(after[0]).toMatchObject({ paraIdx: before[0]!.paraIdx, controlIdx: before[0]!.controlIdx });
    expect(readSelectedPictureSpec(deps)?.spec).toEqual(next);
    expect(next.elements).toHaveLength(13);

    handler.undo();
    expect(readSelectedPictureSpec(deps)?.spec).toEqual(spec);
    expect(listPictures(bridge)).toHaveLength(1);
  });

  it('the edited canvas survives an HWPX save and is re-editable after reopening', () => {
    const { deps, position, doc } = selectedSetup();
    const reopened = new CanvasSession(graphicSpecToDeck(readSelectedPictureSpec(deps)!.spec)!);
    reopened.setRatio('square');
    replacePictureWithPng(deps, position, makePng(20, 20), reopened.toSpec());
    const reloaded = new HwpDocument(doc.exportHwpx());
    const revived = decodeGraphicSpec(descriptionsOf(reloaded)[0])!;
    expect(revived.canvas.ratio).toBe('1:1');
    expect(graphicSpecToDeck(revived)!.slides[0]!.elements).toHaveLength(12);
  });
});
