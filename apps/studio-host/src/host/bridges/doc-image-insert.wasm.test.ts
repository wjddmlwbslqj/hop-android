/**
 * Real rhwp WASM + the real upstream CommandHistory / SnapshotCommand: the behaviour of
 * `insertPngAtCursor` as the editor will see it (insert, size, ONE undo removes, redo restores).
 */
import { CommandHistory } from '@upstream/engine/history';
import { SnapshotCommand } from '@upstream/engine/command';
import { beforeAll, describe, expect, it } from 'vitest';
import { createBlankDocument, createBridgeLike, loadRhwp, makePng } from '../../test-support/real-rhwp';
import {
  createHistoryInputHandler,
  createRealDocBridge,
  listPictures,
  paragraphTexts,
  type CursorPos,
  type HistoryClasses,
  type RealDocBridge,
} from '../../test-support/real-doc-bridge';
import { exportWasmToDocx, loadDocxIntoWasm, type DocxExportWasm } from '../../core/docx';
import { makeDocxTarget } from '../../test-support/docx-fixtures';
import { decodeGraphicSpec, type GraphicSpec } from '../graphic-spec/graphic-spec-codec';
import { mmToHu } from './doc-image-geometry';
import { insertPngAtCursor, type PngInsertDeps, type PngInsertRequest } from './doc-image-insert';

const classes = { CommandHistory, SnapshotCommand } as unknown as HistoryClasses;
const PNG = makePng(8, 4);

const spec: GraphicSpec = {
  v: 1,
  kind: 'diagram',
  canvas: { w: 960, h: 540, ratio: '16:9' },
  createdBy: 'hop',
  elements: [{ kind: 'shape', id: 's1', preset: 'roundRect', x: 10, y: 20, w: 200, h: 80, text: '박스' }],
};

interface Fixture {
  bridge: RealDocBridge;
  handler: ReturnType<typeof createHistoryInputHandler>;
  deps: PngInsertDeps;
  insert(req?: Partial<PngInsertRequest>): ReturnType<typeof insertPngAtCursor>;
}

function fixture(text: string, cursor: CursorPos | null, format?: string): Fixture {
  const doc = createBlankDocument();
  const bridge = createRealDocBridge(doc);
  if (text) bridge.insertText(0, 0, 0, text);
  const handler = createHistoryInputHandler(classes, bridge, { cursor: cursor ?? undefined });
  const live = cursor ? handler : { ...handler, getPosition: () => null, getCursorPosition: () => null };
  const deps: PngInsertDeps = {
    wasm: bridge,
    getInputHandler: () => live as never,
    getDocumentFormat: () => format,
  };
  return {
    bridge,
    handler,
    deps,
    insert: (req = {}) => insertPngAtCursor(deps, { png: PNG, widthPx: 200, heightPx: 100, ...req }),
  };
}

const at = (paragraphIndex: number, charOffset: number): CursorPos => ({ sectionIndex: 0, paragraphIndex, charOffset });

/** the picture descriptions (alt text) in DOCUMENT order */
function descriptionsInOrder(bridge: RealDocBridge): string[] {
  return listPictures(bridge)
    .sort((a, b) => a.paraIdx - b.paraIdx || a.controlIdx - b.controlIdx)
    .map((p) => props(bridge, p.paraIdx, p.controlIdx).description);
}

function props(bridge: RealDocBridge, ppi: number, ci: number) {
  return bridge.getPictureProperties(0, ppi, ci) as { width: number; height: number; treatAsChar: boolean; description: string };
}

describe('insertPngAtCursor with the real engine', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('inserts an inline picture at the caret, sized from its pixels, and does not touch the text', () => {
    const f = fixture('Hello world', at(0, 5));
    const result = f.insert();
    expect(result).toMatchObject({ ok: true, anchor: 'cursor', specCarried: null });
    if (!result.ok) return;
    expect(f.bridge.getParagraphCount(0)).toBe(1);
    expect(paragraphTexts(f.bridge)).toEqual(['Hello world']);
    expect(listPictures(f.bridge)).toHaveLength(1);
    const p = props(f.bridge, result.picture.ppi, result.picture.ci);
    expect(p).toMatchObject({ width: 15000, height: 7500, treatAsChar: true });
    expect(f.handler.state.operations).toEqual(['insertPicture']);
  });

  it('undo removes the picture in one step and redo restores it with the same size', () => {
    const f = fixture('Hello world', at(0, 5));
    const result = f.insert();
    expect(result.ok).toBe(true);
    expect(listPictures(f.bridge)).toHaveLength(1);

    expect(f.handler.undo()).not.toBeNull();
    expect(listPictures(f.bridge)).toHaveLength(0);
    expect(paragraphTexts(f.bridge)).toEqual(['Hello world']);

    expect(f.handler.redo()).not.toBeNull();
    const pictures = listPictures(f.bridge);
    expect(pictures).toHaveLength(1);
    expect(props(f.bridge, pictures[0]!.paraIdx, pictures[0]!.controlIdx)).toMatchObject({ width: 15000, height: 7500 });

    // and once more, to prove the snapshot pair survives repeated round trips
    f.handler.undo();
    expect(listPictures(f.bridge)).toHaveLength(0);
    f.handler.redo();
    expect(listPictures(f.bridge)).toHaveLength(1);
  });

  it('caps the picture to the page text width and to the caller cap, keeping the aspect ratio', () => {
    const wide = fixture('x', at(0, 1));
    const r1 = wide.insert({ widthPx: 4000, heightPx: 2000 });
    if (!r1.ok) throw new Error('insert failed');
    expect(props(wide.bridge, r1.picture.ppi, r1.picture.ci)).toMatchObject({ width: 42520, height: 21260 });

    const capped = fixture('x', at(0, 1));
    const r2 = capped.insert({ widthPx: 4000, heightPx: 2000, maxWidthMm: 148 });
    if (!r2.ok) throw new Error('insert failed');
    const p = props(capped.bridge, r2.picture.ppi, r2.picture.ci);
    expect(p.width).toBe(mmToHu(148));
    expect(Math.abs(p.height - mmToHu(148) / 2)).toBeLessThanOrEqual(1);
  });

  describe('own-paragraph placement (DOCX default)', () => {
    it('mid-text: the picture gets its own paragraph and ONE undo removes split and picture together', () => {
      const f = fixture('Hello world', at(0, 5), 'docx');
      const result = f.insert();
      expect(result).toMatchObject({ ok: true, anchor: 'cursor' });
      if (!result.ok) return;
      expect(paragraphTexts(f.bridge)).toEqual(['Hello', '', ' world']);
      expect(result.picture.ppi).toBe(1);
      expect(listPictures(f.bridge).map((p) => p.paraIdx)).toEqual([1]);

      f.handler.undo();
      expect(paragraphTexts(f.bridge)).toEqual(['Hello world']);
      expect(listPictures(f.bridge)).toHaveLength(0);

      f.handler.redo();
      expect(paragraphTexts(f.bridge)).toEqual(['Hello', '', ' world']);
      expect(listPictures(f.bridge).map((p) => p.paraIdx)).toEqual([1]);
    });

    it('caret at the start of a paragraph: picture first, text follows', () => {
      const f = fixture('Hello world', at(0, 0), 'docx');
      const result = f.insert();
      expect(result.ok).toBe(true);
      expect(paragraphTexts(f.bridge)).toEqual(['', 'Hello world']);
      expect(listPictures(f.bridge).map((p) => p.paraIdx)).toEqual([0]);
      f.handler.undo();
      expect(paragraphTexts(f.bridge)).toEqual(['Hello world']);
    });

    it('caret at the end of a paragraph: text first, picture last', () => {
      const f = fixture('Hello world', at(0, 11), 'docx');
      const result = f.insert();
      expect(result.ok).toBe(true);
      expect(paragraphTexts(f.bridge)).toEqual(['Hello world', '']);
      expect(listPictures(f.bridge).map((p) => p.paraIdx)).toEqual([1]);
      f.handler.undo();
      expect(paragraphTexts(f.bridge)).toEqual(['Hello world']);
    });

    it('an empty paragraph is used as is (no extra paragraphs)', () => {
      const f = fixture('', at(0, 0), 'docx');
      expect(f.insert().ok).toBe(true);
      expect(f.bridge.getParagraphCount(0)).toBe(1);
      expect(listPictures(f.bridge).map((p) => p.paraIdx)).toEqual([0]);
    });

    it('splits at the right place when an inline picture precedes the caret (offset spaces differ)', () => {
      // The editor caret is LOGICAL: with "abc[pic]def" the caret between 'd' and 'e' is logical 5 (text 4).
      // The former version of this test read the caret as a TEXT offset (5 -> between 'e' and 'f'), which is
      // exactly the doc-01 / jr-03 bug: a caret behind a picture was clamped back in front of it.
      const f = fixture('abcdef', at(0, 5), 'hwp');
      const first = f.bridge.insertPicture(0, 0, 3, '', PNG, 3000, 1500, 8, 4, 'png');
      f.bridge.setPictureProperties(0, 0, first.controlIdx, { treatAsChar: true });
      expect(f.bridge.getLogicalLength(0, 0)).toBe(f.bridge.getParagraphLength(0, 0) + 1);

      const result = f.insert({ placement: 'own-paragraph' });
      expect(result.ok).toBe(true);
      // the first picture stays with 'abcd'; 'ef' follows the new picture paragraph
      expect(paragraphTexts(f.bridge)).toEqual(['abcd', '', 'ef']);
      expect(listPictures(f.bridge).map((p) => p.paraIdx).sort()).toEqual([0, 1]);

      f.handler.undo();
      expect(paragraphTexts(f.bridge)).toEqual(['abcdef']);
      expect(listPictures(f.bridge).map((p) => p.paraIdx)).toEqual([0]);
    });

    it('three consecutive inserts keep their order (doc-01 / jr-03), also after DOCX save and reopen', async () => {
      const f = fixture('', at(0, 0), 'docx');
      for (const alt of ['FIRST', 'SECOND', 'THIRD']) expect(f.insert({ altText: alt }).ok).toBe(true);
      expect(descriptionsInOrder(f.bridge)).toEqual(['FIRST', 'SECOND', 'THIRD']);
      expect(f.bridge.getParagraphCount(0)).toBe(3);

      const saved = await exportWasmToDocx({ ...createBridgeLike(f.bridge.doc), doc: f.bridge.doc } as unknown as DocxExportWasm);
      const reopened = createBlankDocument();
      try {
        await loadDocxIntoWasm(makeDocxTarget(reopened), saved, 'order.docx');
        expect(descriptionsInOrder(createRealDocBridge(reopened))).toEqual(['FIRST', 'SECOND', 'THIRD']);
      } finally {
        reopened.free();
      }
    });

    it('consecutive inserts after text keep their order too, and ONE undo removes only the last one', () => {
      const f = fixture('Hello world', at(0, 5), 'docx');
      for (const alt of ['A', 'B', 'C']) expect(f.insert({ altText: alt }).ok).toBe(true);
      expect(descriptionsInOrder(f.bridge)).toEqual(['A', 'B', 'C']);
      expect(paragraphTexts(f.bridge)).toEqual(['Hello', '', '', '', ' world']);
      f.handler.undo();
      expect(descriptionsInOrder(f.bridge)).toEqual(['A', 'B']);
    });

    it('the caret behind a picture-only paragraph sits behind the picture, not clamped in front of it', () => {
      const f = fixture('', at(0, 0), 'docx');
      expect(f.insert({ altText: 'A' }).ok).toBe(true);
      expect(f.handler.state.cursor).toMatchObject({ paragraphIndex: 0, charOffset: 1 });
    });

    it('the document-end fallback appends behind a picture-only last paragraph', () => {
      const f = fixture('', null, 'docx');
      for (const alt of ['A', 'B']) expect(f.insert({ altText: alt }).ok).toBe(true);
      expect(descriptionsInOrder(f.bridge)).toEqual(['A', 'B']);
    });
  });

  describe('inline placement (Hangul default)', () => {
    it('consecutive inserts in an EMPTY paragraph keep their order (raw positions are handed out 0,1,2)', () => {
      const f = fixture('', at(0, 0), 'hwp');
      for (const alt of ['A', 'B', 'C', 'D']) expect(f.insert({ altText: alt }).ok).toBe(true);
      expect(f.bridge.getParagraphCount(0)).toBe(1);
      expect(descriptionsInOrder(f.bridge)).toEqual(['A', 'B', 'C', 'D']);
    });

    it('consecutive inserts at the end of a text keep their order', () => {
      const f = fixture('Hello', at(0, 5), 'hwp');
      for (const alt of ['A', 'B', 'C']) expect(f.insert({ altText: alt }).ok).toBe(true);
      expect(descriptionsInOrder(f.bridge)).toEqual(['A', 'B', 'C']);
      expect(f.handler.state.cursor).toMatchObject({ paragraphIndex: 0, charOffset: 'Hello'.length + 3 });
    });

    it('mid-line consecutive inserts keep their order and the caret follows each picture (logical, like the editor)', () => {
      const f = fixture('ABCDEFG', at(0, 3), 'hwp');
      expect(f.insert({ altText: 'A' }).ok).toBe(true);
      // behind the picture = logical 4 (text offset 3): the same position the editor's own insert hands back
      expect(f.handler.state.cursor).toMatchObject({ paragraphIndex: 0, charOffset: 4 });
      expect(f.bridge.logicalToTextOffset(0, 0, 4)).toBe(3);
      for (const alt of ['B', 'C']) expect(f.insert({ altText: alt }).ok).toBe(true);
      expect(descriptionsInOrder(f.bridge)).toEqual(['A', 'B', 'C']);
      expect(paragraphTexts(f.bridge)).toEqual(['ABCDEFG']);
      expect(f.handler.state.cursor).toMatchObject({ charOffset: 6 });
    });
  });

  it('places the picture below a table when the caret is inside one, leaving the table where it is', () => {
    const f = fixture('', at(0, 0), 'hwp');
    const table = f.bridge.createTable(0, 0, 0, 2, 2);
    expect(table.ok).toBe(true);
    const tableLayouts = () =>
      f.bridge.getPageControlLayout(0).controls.filter((c) => c.type === 'table').map((c) => `${c.paraIdx}:${c.controlIdx}`);
    const before = tableLayouts();
    expect(before).toHaveLength(1);

    f.handler.state.cursor = {
      sectionIndex: 0, paragraphIndex: 0, charOffset: 0, parentParaIndex: table.paraIdx,
      controlIndex: table.controlIdx, cellIndex: 0, cellParaIndex: 0,
    };
    const result = f.insert();
    expect(result).toMatchObject({ ok: true, anchor: 'below-table' });
    if (!result.ok) return;
    expect(tableLayouts()).toEqual(before);
    expect(result.picture.ppi).toBeGreaterThan(table.paraIdx);
    expect(listPictures(f.bridge).map((p) => p.paraIdx)).toEqual([result.picture.ppi]);

    f.handler.undo();
    expect(tableLayouts()).toEqual(before);
    expect(listPictures(f.bridge)).toHaveLength(0);
    f.handler.redo();
    expect(tableLayouts()).toEqual(before);
    expect(listPictures(f.bridge)).toHaveLength(1);
  });

  it('falls back to the end of the document when there is no caret', () => {
    const f = fixture('Hello world', null);
    const result = f.insert();
    expect(result).toMatchObject({ ok: true, anchor: 'document-end' });
    expect(paragraphTexts(f.bridge)).toEqual(['Hello world']);
    expect(listPictures(f.bridge)).toHaveLength(1);
  });

  it('puts a re-edit spec into the picture description and keeps the alt text readable', () => {
    const f = fixture('Hello', at(0, 5));
    const result = f.insert({ spec, altText: 'Process diagram' });
    expect(result).toMatchObject({ ok: true, specCarried: true });
    if (!result.ok) return;
    const description = props(f.bridge, result.picture.ppi, result.picture.ci).description;
    expect(description.split('\n')[0]).toBe('Process diagram');
    expect(decodeGraphicSpec(description)).toEqual(spec);
  });

  it('rolls everything back, including the paragraph split, when the picture step fails', () => {
    const f = fixture('Hello world', at(0, 5), 'docx');
    const failing = {
      ...f.bridge,
      insertPicture: () => {
        throw new Error('boom');
      },
    };
    const deps: PngInsertDeps = { ...f.deps, getInputHandler: () => createHistoryInputHandler(classes, failing as never, { cursor: at(0, 5) }) as never };
    const result = insertPngAtCursor(deps, { png: PNG, widthPx: 200, heightPx: 100 });
    expect(result).toMatchObject({ ok: false, reason: 'engine-error', message: 'boom' });
    expect(paragraphTexts(f.bridge)).toEqual(['Hello world']);
    expect(listPictures(f.bridge)).toHaveLength(0);
  });

  it('rejects bad input before touching the document or the history', () => {
    const f = fixture('Hello', at(0, 5));
    expect(f.insert({ png: Uint8Array.of(1, 2, 3) })).toMatchObject({ ok: false, reason: 'invalid-image' });
    expect(f.insert({ widthPx: 0 })).toMatchObject({ ok: false, reason: 'invalid-image' });
    expect(f.handler.state.operations).toEqual([]);
    expect(f.handler.undo()).toBeNull();
    expect(listPictures(f.bridge)).toHaveLength(0);
  });
});
