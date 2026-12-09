import { describe, expect, it } from 'vitest';
import { GRAPHIC_CARRIER_PREFIX, encodeGraphicSpec, type GraphicSpec } from '../graphic-spec/graphic-spec-codec';
import { pngDimensions } from './doc-image-geometry';
import {
  readSelectedPictureSpec,
  replacePictureWithPng,
  type PictureOpWasm,
  type PictureSpecDeps,
  type PictureSpecInputHandler,
} from './doc-picture-spec';

const spec: GraphicSpec = {
  v: 1, kind: 'chart', canvas: { w: 400, h: 300, ratio: '4:3' }, createdBy: 'hop',
  elements: [{ kind: 'chart', id: 'c', x: 0, y: 0, w: 400, h: 300 }],
};
const description = encodeGraphicSpec(spec, 'Sales') as string;

function png(width: number, height: number): Uint8Array {
  const bytes = new Uint8Array(40);
  bytes.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  new DataView(bytes.buffer).setUint32(16, width);
  new DataView(bytes.buffer).setUint32(20, height);
  return bytes;
}

interface Calls {
  assigned: unknown[][];
  props: Array<{ via: 'body' | 'cell'; args: unknown[] }>;
}

function fake(selected: object | null, ...override: [] | [unknown]) {
  const text = override.length > 0 ? override[0] : description;
  const calls: Calls = { assigned: [], props: [] };
  const op: PictureOpWasm = {
    assignPictureImage: (...args) => {
      calls.assigned.push(args);
      return { ok: true };
    },
    setPictureProperties: (...args) => {
      calls.props.push({ via: 'body', args });
      return { ok: true };
    },
    setCellPicturePropertiesByPath: (...args) => {
      calls.props.push({ via: 'cell', args });
      return { ok: true };
    },
  };
  const handler: PictureSpecInputHandler = {
    getSelectedPictureRef: () => selected as never,
    executeOperation: (desc) => {
      desc.operation(op);
    },
  };
  const deps: PictureSpecDeps = {
    wasm: {
      getPictureProperties: () => ({ description: text, width: 20000, height: 10000 }),
      getCellPicturePropertiesByPath: () => ({ description: text, width: 12000, height: 6000 }),
    },
    getInputHandler: () => handler,
  };
  return { deps, calls };
}

const CELL_PATH = [{ controlIndex: 1, cellIndex: 2, cellParaIndex: 0 }];

describe('pngDimensions', () => {
  it('reads the IHDR size and rejects everything else', () => {
    expect(pngDimensions(png(320, 200))).toEqual({ width: 320, height: 200 });
    expect(pngDimensions(png(0, 5))).toBeNull();
    expect(pngDimensions(png(70000, 5))).toBeNull();
    expect(pngDimensions(Uint8Array.of(1, 2, 3))).toBeNull();
  });
});

describe('readSelectedPictureSpec (fake engine)', () => {
  it('routes body and cell pictures to the matching property reader', () => {
    const body = fake({ sec: 0, ppi: 3, ci: 1, type: 'image' });
    expect(readSelectedPictureSpec(body.deps)).toEqual({ spec, position: { sec: 0, ppi: 3, ci: 1 } });
    const cell = fake({ sec: 0, ppi: 3, ci: 0, type: 'image', cellPath: CELL_PATH });
    expect(readSelectedPictureSpec(cell.deps)?.position).toEqual({ sec: 0, ppi: 3, ci: 0, cellPath: CELL_PATH });
  });

  it('never throws and never trusts a hostile description', () => {
    const selected = { sec: 0, ppi: 3, ci: 1, type: 'image' };
    for (const text of [undefined, null, 42, '', 'plain alt', `${GRAPHIC_CARRIER_PREFIX}!!!`, `${GRAPHIC_CARRIER_PREFIX}AAAA`, 'x'.repeat(500000)]) {
      expect(readSelectedPictureSpec(fake(selected, text).deps)).toBeNull();
    }
    const throwing: PictureSpecDeps = {
      wasm: { getPictureProperties: () => { throw new Error('gone'); } },
      getInputHandler: () => ({ getSelectedPictureRef: () => selected as never, executeOperation: () => undefined }),
    };
    expect(readSelectedPictureSpec(throwing)).toBeNull();
    expect(readSelectedPictureSpec({ ...throwing, getInputHandler: () => { throw new Error('no editor'); } })).toBeNull();
    expect(readSelectedPictureSpec({ ...throwing, getInputHandler: () => null })).toBeNull();
  });

  it('ignores non-image objects, header/footer and note pictures and malformed references', () => {
    for (const ref of [
      { sec: 0, ppi: 3, ci: 1, type: 'shape' },
      { sec: 0, ppi: 3, ci: 1, type: 'image', headerFooter: { kind: 'header' } },
      { sec: 0, ppi: 3, ci: 1, type: 'image', noteRef: {} },
      { sec: -1, ppi: 3, ci: 1, type: 'image' },
      { sec: 0, ppi: 1.5, ci: 1, type: 'image' },
      { sec: 0, ppi: 3, ci: '1', type: 'image' },
    ]) {
      expect(readSelectedPictureSpec(fake(ref).deps)).toBeNull();
    }
  });
});

describe('replacePictureWithPng (fake engine)', () => {
  it('keeps the width, follows the aspect ratio, keeps the alt text and clears the crop', () => {
    const f = fake({ sec: 0, ppi: 3, ci: 1, type: 'image' });
    const result = replacePictureWithPng(f.deps, { sec: 0, ppi: 3, ci: 1 }, png(300, 100), spec);
    expect(result).toMatchObject({ ok: true, specCarried: true });
    expect(f.calls.assigned).toHaveLength(1);
    expect(f.calls.assigned[0]!.slice(0, 4)).toEqual([0, 3, '', 1]);
    expect(f.calls.assigned[0]!.slice(5)).toEqual([300, 100, 'png']);
    const [props] = f.calls.props;
    expect(props).toMatchObject({ via: 'body', args: [0, 3, 1, { width: 20000, height: 6667, cropLeft: 0, cropTop: 0, cropRight: 0, cropBottom: 0 }] });
    expect(String((props!.args[3] as { description: string }).description).split('\n')[0]).toBe('Sales');
  });

  it('uses the cell path variants for pictures inside table cells', () => {
    const f = fake(null);
    const result = replacePictureWithPng(f.deps, { sec: 0, ppi: 3, ci: 0, cellPath: CELL_PATH }, png(100, 100), spec);
    expect(result.ok).toBe(true);
    expect(f.calls.assigned[0]![2]).toBe(JSON.stringify(CELL_PATH));
    expect(f.calls.props[0]).toMatchObject({ via: 'cell', args: [0, 3, CELL_PATH, 0, { width: 12000, height: 12000 }] });
  });

  it('reports engine failures and refused operations', () => {
    const failing = fake(null);
    const throwing: PictureSpecDeps = {
      ...failing.deps,
      getInputHandler: () => ({
        executeOperation: () => {
          throw new Error('rollback');
        },
      }),
    };
    expect(replacePictureWithPng(throwing, { sec: 0, ppi: 3, ci: 1 }, png(10, 10), spec)).toMatchObject({
      ok: false, reason: 'engine-error', message: 'rollback',
    });
    const refused: PictureSpecDeps = { ...failing.deps, getInputHandler: () => ({ executeOperation: () => undefined }) };
    expect(replacePictureWithPng(refused, { sec: 0, ppi: 3, ci: 1 }, png(10, 10), spec)).toMatchObject({ ok: false, reason: 'not-editable' });
  });

  it('treats an engine that answers ok:false as a failed step', () => {
    const f = fake(null);
    const handler: PictureSpecInputHandler = {
      executeOperation: (desc) => {
        desc.operation({
          assignPictureImage: () => ({ ok: false }),
          setPictureProperties: () => ({ ok: true }),
        });
      },
    };
    const result = replacePictureWithPng({ ...f.deps, getInputHandler: () => handler }, { sec: 0, ppi: 3, ci: 1 }, png(10, 10), spec);
    expect(result).toMatchObject({ ok: false, reason: 'engine-error', message: 'assignPictureImage failed' });
  });
});
