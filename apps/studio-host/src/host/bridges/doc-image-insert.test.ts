import { describe, expect, it } from 'vitest';
import { decodeGraphicSpec, type GraphicSpec } from '../graphic-spec/graphic-spec-codec';
import { mmToHu } from './doc-image-geometry';
import {
  insertPngAtCursor,
  type PngInsertDeps,
  type PngInsertInputHandler,
  type PngOpWasm,
} from './doc-image-insert';

const PNG = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...new Array(40).fill(1)]);

const spec: GraphicSpec = {
  v: 1,
  kind: 'chart',
  canvas: { w: 400, h: 300, ratio: '4:3' },
  createdBy: 'hop',
  elements: [{ kind: 'chart', id: 'c1', chartType: 'bar', x: 0, y: 0, w: 400, h: 300, series: [{ name: 'S', values: [1, 2, 3] }] }],
};

interface Recorder {
  deps: PngInsertDeps;
  ih: PngInsertInputHandler;
  ops: string[];
  inserted: Array<Record<string, unknown>>;
  props: Array<Record<string, unknown>>;
}

function fakeDeps(options: {
  cursor?: object | null;
  noHandler?: boolean;
  pageCount?: number;
  format?: string;
  failInsert?: boolean;
  rejectOperation?: boolean;
  separateCaret?: boolean;
} = {}): Recorder {
  const rec: Recorder = { ops: [], inserted: [], props: [], deps: null as never, ih: null as never };
  const splitter = {
    getParagraphLength: () => 30,
    getLogicalLength: () => 30,
    textToLogicalOffset: (_sec: number, _para: number, text: number) => text,
    splitParagraph: () => JSON.stringify({ ok: true }),
  };
  const op: PngOpWasm = {
    ...splitter,
    insertPicture: (sec, para, off, cellPath, data, w, h, nw, nh, ext, desc) => {
      rec.inserted.push({ sec, para, off, cellPath, bytes: data.length, w, h, nw, nh, ext, desc });
      return options.failInsert ? { ok: false } : { ok: true, paraIdx: para, controlIdx: 0, logicalOffset: off + 1 };
    },
    setPictureProperties: (_s, _p, _c, props) => {
      rec.props.push(props);
      return { ok: true };
    },
  };
  rec.ih = {
    getPosition: () => (options.cursor === undefined ? { sectionIndex: 0, paragraphIndex: 2, charOffset: 4 } : (options.cursor as never)),
    isInSeparateCaretSpace: () => options.separateCaret === true,
    executeOperation: (desc) => {
      rec.ops.push(desc.operationType);
      if (options.rejectOperation) return;
      desc.operation(op);
    },
  };
  rec.deps = {
    wasm: {
      pageCount: options.pageCount ?? 1,
      getSectionCount: () => 1,
      getParagraphCount: () => 6,
      getParagraphLength: () => 30,
      getPageDef: () => ({ width: 59528, height: 84186, marginLeft: 8504, marginRight: 8504, marginTop: 5668, marginBottom: 4252 }),
    },
    getInputHandler: () => (options.noHandler ? null : rec.ih),
    getDocumentFormat: () => options.format,
  };
  return rec;
}

describe('insertPngAtCursor (fake engine)', () => {
  it('inserts at the caret in one snapshot operation, as an inline picture', () => {
    const rec = fakeDeps();
    const result = insertPngAtCursor(rec.deps, { png: PNG, widthPx: 200, heightPx: 100, altText: 'Diagram' });
    expect(result).toMatchObject({ ok: true, anchor: 'cursor', specCarried: null, picture: { sec: 0, ppi: 2, ci: 0 } });
    expect(rec.ops).toEqual(['insertPicture']);
    expect(rec.inserted).toHaveLength(1);
    expect(rec.inserted[0]).toMatchObject({
      sec: 0, para: 2, off: 4, cellPath: '', w: 15000, h: 7500, nw: 200, nh: 100, ext: 'png', desc: 'Diagram',
    });
    expect(rec.props).toEqual([{ treatAsChar: true }]);
  });

  it('caps the width to the text area and to the caller cap', () => {
    const wide = fakeDeps();
    insertPngAtCursor(wide.deps, { png: PNG, widthPx: 4000, heightPx: 2000 });
    expect(wide.inserted[0]).toMatchObject({ w: 42520, h: 21260 });
    const capped = fakeDeps();
    insertPngAtCursor(capped.deps, { png: PNG, widthPx: 4000, heightPx: 2000, maxWidthMm: 148 });
    expect(capped.inserted[0]?.w).toBe(mmToHu(148));
  });

  it('defaults to own-paragraph placement for DOCX only', () => {
    const docx = fakeDeps({ format: 'docx' });
    insertPngAtCursor(docx.deps, { png: PNG, widthPx: 100, heightPx: 100 });
    expect(docx.inserted[0]?.para).toBe(3); // split twice around the caret, picture in the middle paragraph
    const hwp = fakeDeps({ format: 'hwp' });
    insertPngAtCursor(hwp.deps, { png: PNG, widthPx: 100, heightPx: 100 });
    expect(hwp.inserted[0]).toMatchObject({ para: 2, off: 4 });
    const forced = fakeDeps({ format: 'hwpx' });
    insertPngAtCursor(forced.deps, { png: PNG, widthPx: 100, heightPx: 100, placement: 'own-paragraph' });
    expect(forced.inserted[0]?.para).toBe(3);
  });

  it('falls back to the end of the document without a caret', () => {
    const rec = fakeDeps({ cursor: null });
    expect(insertPngAtCursor(rec.deps, { png: PNG, widthPx: 100, heightPx: 100 })).toMatchObject({ ok: true, anchor: 'document-end' });
    expect(rec.inserted[0]).toMatchObject({ para: 5, off: 30 });
    const separate = fakeDeps({ separateCaret: true });
    expect(insertPngAtCursor(separate.deps, { png: PNG, widthPx: 100, heightPx: 100 })).toMatchObject({ anchor: 'document-end' });
  });

  it('embeds the spec as a decodable carrier in the description, first line readable', () => {
    const rec = fakeDeps();
    const result = insertPngAtCursor(rec.deps, { png: PNG, widthPx: 100, heightPx: 100, altText: 'Quarterly sales', spec });
    expect(result).toMatchObject({ ok: true, specCarried: true });
    const description = String(rec.inserted[0]?.desc);
    expect(description.split('\n')[0]).toBe('Quarterly sales');
    expect(decodeGraphicSpec(description)).toEqual(spec);
  });

  it('degrades to the plain alt text when the spec cannot be carried', () => {
    const rec = fakeDeps();
    const huge: GraphicSpec = { ...spec, elements: [{ blob: 'x'.repeat(300000) }] };
    const result = insertPngAtCursor(rec.deps, { png: PNG, widthPx: 100, heightPx: 100, altText: 'Plain', spec: huge });
    expect(result).toMatchObject({ ok: true, specCarried: false });
    expect(rec.inserted[0]?.desc).toBe('Plain');
  });

  it('reports every failure without touching the document', () => {
    const cases: Array<[string, Recorder, Partial<Parameters<typeof insertPngAtCursor>[1]>]> = [
      ['no-input-handler', fakeDeps({ noHandler: true }), {}],
      ['no-document', fakeDeps({ pageCount: 0 }), {}],
      ['invalid-image', fakeDeps(), { png: Uint8Array.of(1, 2, 3) }],
      ['invalid-image', fakeDeps(), { widthPx: 0 }],
      ['invalid-image', fakeDeps(), { heightPx: Number.NaN }],
    ];
    for (const [reason, rec, patch] of cases) {
      const result = insertPngAtCursor(rec.deps, { png: PNG, widthPx: 100, heightPx: 100, ...patch });
      expect(result).toMatchObject({ ok: false, reason });
      expect(rec.ops).toEqual([]);
    }
  });

  it('maps a failing engine call to engine-error and a refused operation to not-editable', () => {
    const failing = fakeDeps({ failInsert: true });
    expect(insertPngAtCursor(failing.deps, { png: PNG, widthPx: 100, heightPx: 100 })).toMatchObject({
      ok: false, reason: 'engine-error', message: 'insertPicture failed',
    });
    const readOnly = fakeDeps({ rejectOperation: true });
    expect(insertPngAtCursor(readOnly.deps, { png: PNG, widthPx: 100, heightPx: 100 })).toMatchObject({ ok: false, reason: 'not-editable' });
  });
});
