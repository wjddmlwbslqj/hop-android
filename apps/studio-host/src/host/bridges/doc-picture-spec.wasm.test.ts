/** Re-edit round trip on the real engine: select picture -> read spec -> replace bitmap + spec -> undo/redo. */
import { CommandHistory } from '@upstream/engine/history';
import { SnapshotCommand } from '@upstream/engine/command';
import { HwpDocument } from '@wasm/rhwp.js';
import { beforeAll, describe, expect, it } from 'vitest';
import { createBlankDocument, loadRhwp, makePng } from '../../test-support/real-rhwp';
import {
  createHistoryInputHandler,
  createRealDocBridge,
  listPictures,
  type HistoryClasses,
} from '../../test-support/real-doc-bridge';
import { decodeGraphicSpec, type GraphicSpec } from '../graphic-spec/graphic-spec-codec';
import { insertPngAtCursor } from './doc-image-insert';
import {
  readSelectedPictureSpec,
  replacePictureWithPng,
  type PictureSpecDeps,
  type PictureSpecInputHandler,
} from './doc-picture-spec';

const classes = { CommandHistory, SnapshotCommand } as unknown as HistoryClasses;

const specA: GraphicSpec = {
  v: 1, kind: 'diagram', canvas: { w: 960, h: 540, ratio: '16:9' }, createdBy: 'hop',
  elements: [{ kind: 'shape', id: 'a', preset: 'rect', x: 1, y: 2, w: 3, h: 4, text: 'A' }],
};
const specB: GraphicSpec = {
  v: 1, kind: 'diagram', canvas: { w: 540, h: 540, ratio: '1:1' }, createdBy: 'hop',
  elements: [{ kind: 'shape', id: 'b', preset: 'ellipse', x: 5, y: 6, w: 7, h: 8, text: '둘' }],
};

function setup() {
  const doc = createBlankDocument();
  const bridge = createRealDocBridge(doc);
  bridge.insertText(0, 0, 0, 'Hello');
  const handler = createHistoryInputHandler(classes, bridge, { cursor: { sectionIndex: 0, paragraphIndex: 0, charOffset: 5 } });
  const inserted = insertPngAtCursor(
    { wasm: bridge, getInputHandler: () => handler as never },
    { png: makePng(16, 8), widthPx: 400, heightPx: 200, spec: specA, altText: 'Flow chart' },
  );
  if (!inserted.ok) throw new Error('insert failed');
  const { sec, ppi, ci } = inserted.picture;
  handler.state.selectedPicture = { sec, ppi, ci, type: 'image' };
  const deps: PictureSpecDeps = {
    wasm: bridge,
    getInputHandler: () => handler as unknown as PictureSpecInputHandler,
  };
  const props = () => bridge.getPictureProperties(sec, ppi, ci) as { width: number; height: number; description: string };
  return { doc, bridge, handler, deps, position: { sec, ppi, ci }, props };
}

describe('re-editing a document picture on the real engine', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('reads the spec of the selected picture together with its position', () => {
    const { deps, position } = setup();
    const selected = readSelectedPictureSpec(deps);
    expect(selected).toEqual({ spec: specA, position });
  });

  it('returns null for a plain picture, no selection, other object types and unsupported places', () => {
    const f = setup();
    f.bridge.setPictureProperties(0, f.position.ppi, f.position.ci, { description: 'just a photo' });
    expect(readSelectedPictureSpec(f.deps)).toBeNull();

    const g = setup();
    g.handler.state.selectedPicture = null;
    expect(readSelectedPictureSpec(g.deps)).toBeNull();

    const h = setup();
    h.handler.state.selectedPicture = { ...h.position, type: 'shape' } as never;
    expect(readSelectedPictureSpec(h.deps)).toBeNull();

    const i = setup();
    i.handler.state.selectedPicture = { ...i.position, type: 'image', headerFooter: { kind: 'header' } } as never;
    expect(readSelectedPictureSpec(i.deps)).toBeNull();

    const j = setup();
    j.handler.state.selectedPicture = { sec: 0, ppi: 99, ci: 99, type: 'image' };
    expect(readSelectedPictureSpec(j.deps)).toBeNull();
  });

  it('replaces bitmap and spec, keeps the user width and alt text, follows the new aspect ratio', () => {
    const f = setup();
    f.bridge.setPictureProperties(0, f.position.ppi, f.position.ci, { width: 21000, height: 10500 });
    const oldBytes = f.bridge.getControlImageData(0, f.position.ppi, '', f.position.ci).byteLength;

    const result = replacePictureWithPng(f.deps, f.position, makePng(12, 12), specB);
    expect(result).toMatchObject({ ok: true, specCarried: true });

    const p = f.props();
    expect(p.width).toBe(21000);
    expect(p.height).toBe(21000); // new bitmap is square
    expect(p.description.split('\n')[0]).toBe('Flow chart');
    expect(decodeGraphicSpec(p.description)).toEqual(specB);
    expect(f.bridge.getControlImageData(0, f.position.ppi, '', f.position.ci).byteLength).not.toBe(oldBytes);
    expect(readSelectedPictureSpec(f.deps)?.spec).toEqual(specB);
    expect(listPictures(f.bridge)).toHaveLength(1);
  });

  it('re-edit with a new summary replaces the alt text instead of keeping the old first line (doc-03)', () => {
    const f = setup();
    expect(f.props().description.split('\n')[0]).toBe('Flow chart');
    const result = replacePictureWithPng(f.deps, f.position, makePng(12, 12), specB, 'Pie chart: share by region');
    expect(result).toMatchObject({ ok: true, specCarried: true });
    const description = f.props().description;
    expect(description.split('\n')[0]).toBe('Pie chart: share by region');
    expect(description).not.toContain('Flow chart');
    expect(decodeGraphicSpec(description)).toEqual(specB);

    // one undo brings the previous alt text back together with the previous spec
    f.handler.undo();
    expect(f.props().description.split('\n')[0]).toBe('Flow chart');
  });

  it('a too-large spec still takes the new summary as the plain alt text (doc-03)', () => {
    const f = setup();
    const huge: GraphicSpec = { ...specB, elements: [{ blob: 'x'.repeat(300000) }] };
    const result = replacePictureWithPng(f.deps, f.position, makePng(12, 12), huge, 'Dense diagram');
    expect(result).toMatchObject({ ok: true, specCarried: false });
    expect(f.props().description).toBe('Dense diagram');
  });

  it('one undo restores bitmap, size and spec; redo brings the edit back', () => {
    const f = setup();
    f.bridge.setPictureProperties(0, f.position.ppi, f.position.ci, { width: 21000, height: 10500 });
    const before = { ...f.props(), bytes: f.bridge.getControlImageData(0, f.position.ppi, '', f.position.ci).byteLength };
    replacePictureWithPng(f.deps, f.position, makePng(12, 12), specB);
    const edited = f.props();

    f.handler.undo();
    const undone = f.props();
    expect(undone).toMatchObject({ width: before.width, height: before.height, description: before.description });
    expect(f.bridge.getControlImageData(0, f.position.ppi, '', f.position.ci).byteLength).toBe(before.bytes);
    expect(decodeGraphicSpec(undone.description)).toEqual(specA);

    f.handler.redo();
    expect(f.props()).toMatchObject({ width: edited.width, height: edited.height, description: edited.description });
    expect(decodeGraphicSpec(f.props().description)).toEqual(specB);
  });

  it('the edited spec survives an HWPX and an HWP save as well', () => {
    const f = setup();
    replacePictureWithPng(f.deps, f.position, makePng(12, 12), specB);
    for (const bytes of [f.doc.exportHwpx(), f.doc.exportHwp()]) {
      const reloaded = createRealDocBridge(new HwpDocument(bytes));
      const [pic] = listPictures(reloaded);
      const description = (reloaded.getPictureProperties(0, pic!.paraIdx, pic!.controlIdx) as { description: string }).description;
      expect(decodeGraphicSpec(description)).toEqual(specB);
      expect(description.split('\n')[0]).toBe('Flow chart');
    }
  });

  it('a spec too large to carry still replaces the bitmap but drops the stale spec', () => {
    const f = setup();
    const huge: GraphicSpec = { ...specB, elements: [{ blob: 'x'.repeat(300000) }] };
    const result = replacePictureWithPng(f.deps, f.position, makePng(12, 12), huge);
    expect(result).toMatchObject({ ok: true, specCarried: false });
    expect(f.props().description).toBe('Flow chart');
    expect(readSelectedPictureSpec(f.deps)).toBeNull();
  });

  it('rolls back completely when a step fails mid-operation', () => {
    const f = setup();
    const before = f.props();
    const bytesBefore = f.bridge.getControlImageData(0, f.position.ppi, '', f.position.ci).byteLength;
    const failing = {
      ...f.bridge,
      setPictureProperties: () => {
        throw new Error('boom');
      },
    };
    const handler = createHistoryInputHandler(classes, failing as never);
    const result = replacePictureWithPng(
      { wasm: f.bridge, getInputHandler: () => handler as unknown as PictureSpecInputHandler },
      f.position, makePng(12, 12), specB,
    );
    expect(result).toMatchObject({ ok: false, reason: 'engine-error', message: 'boom' });
    expect(f.props()).toEqual(before);
    expect(f.bridge.getControlImageData(0, f.position.ppi, '', f.position.ci).byteLength).toBe(bytesBefore);
    expect(decodeGraphicSpec(f.props().description)).toEqual(specA);
  });

  it('rejects bad input and missing pictures without touching the history', () => {
    const f = setup();
    const ops = f.handler.state.operations.length;
    expect(replacePictureWithPng(f.deps, f.position, Uint8Array.of(1, 2, 3), specB)).toMatchObject({ ok: false, reason: 'invalid-image' });
    expect(replacePictureWithPng(f.deps, { sec: 0, ppi: 42, ci: 7 }, makePng(4, 4), specB)).toMatchObject({ ok: false, reason: 'not-found' });
    expect(replacePictureWithPng({ ...f.deps, getInputHandler: () => null }, f.position, makePng(4, 4), specB))
      .toMatchObject({ ok: false, reason: 'no-input-handler' });
    expect(f.handler.state.operations.length).toBe(ops);
  });
});
