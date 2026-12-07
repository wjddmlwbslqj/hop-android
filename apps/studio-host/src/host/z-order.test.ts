import { describe, expect, it, vi } from 'vitest';
import {
  applyMixedObjectZOrder,
  compareRenderOrder,
  computeParaInList,
  type ControlLayoutOrderEntry,
  type ZOrderWasm,
} from './z-order';

describe('z-order', () => {
  it('computes section-flattened paraInList offsets accurately', () => {
    const wasm: ZOrderWasm = {
      pageCount: 1,
      getParagraphCount: (sec) => (sec === 0 ? 4 : sec === 1 ? 6 : 0),
      getPageControlLayout: () => ({ controls: [] }),
    };
    expect(computeParaInList(wasm, 0, 2)).toBe(2);
    expect(computeParaInList(wasm, 1, 3)).toBe(7);
    expect(computeParaInList(wasm, 2, 1)).toBe(11);
  });

  it('sorts render order lexicographically by (plane, zOrder, stableIndex)', () => {
    const a: ControlLayoutOrderEntry = { type: 'shape', plane: 0, zOrder: 10, stableIndex: [0, 0, 1] };
    const b: ControlLayoutOrderEntry = { type: 'image', plane: 2, zOrder: 0, stableIndex: [0, 0, 0] };
    const c: ControlLayoutOrderEntry = { type: 'image', plane: 2, zOrder: 1, stableIndex: [0, 0, 0] };
    const d: ControlLayoutOrderEntry = { type: 'shape', plane: 2, zOrder: 1, stableIndex: [0, 0, 2] };
    expect([d, c, a, b].sort(compareRenderOrder)).toEqual([a, b, c, d]);
  });

  it('reorders Shape and Picture together via setControlZOrderAt + cache touch', () => {
    let controls: ControlLayoutOrderEntry[] = [
      { type: 'image', secIdx: 0, paraIdx: 0, controlIdx: 0, plane: 2, zOrder: 1, stableIndex: [0, 0, 0] },
      { type: 'shape', secIdx: 0, paraIdx: 0, controlIdx: 1, plane: 2, zOrder: 2, stableIndex: [0, 0, 1] },
    ];
    const setControlZOrderAt = vi.fn(() => {
      controls = [
        { type: 'image', secIdx: 0, paraIdx: 0, controlIdx: 0, plane: 2, zOrder: 3, stableIndex: [0, 0, 0] },
        { type: 'shape', secIdx: 0, paraIdx: 0, controlIdx: 1, plane: 2, zOrder: 2, stableIndex: [0, 0, 1] },
      ];
      return JSON.stringify({ ok: true, moved: true });
    });
    const setPictureProperties = vi.fn();

    const wasm: ZOrderWasm = {
      pageCount: 1,
      getParagraphCount: () => 2,
      getPageControlLayout: () => ({ controls }),
      setPictureProperties,
      doc: { setControlZOrderAt },
    };

    const res = applyMixedObjectZOrder(wasm, { sec: 0, ppi: 0, ci: 0, type: 'image' }, 'front');
    expect(res).toEqual({ ok: true, moved: true });
    expect(setControlZOrderAt).toHaveBeenCalledWith(0, 0, 'front');
    expect(setPictureProperties).toHaveBeenCalledWith(0, 0, 0, {});
  });

  it('falls back to applyShapeZOrderPairs when Shape lags behind Picture with same plane', () => {
    let shapeZ = 0;
    const pictureZ = 5;
    const setControlZOrderAt = vi.fn(() => JSON.stringify({ ok: true, moved: false }));
    const applyShapeZOrderPairs = vi.fn((_sec: number, json: string) => {
      const pairs = JSON.parse(json) as Array<{ ppi: number; ci: number; z: number }>;
      for (const p of pairs) {
        if (p.ci === 1) shapeZ = p.z;
      }
      return { ok: true, applied: pairs.length };
    });
    const setShapeProperties = vi.fn();

    const wasm: ZOrderWasm = {
      pageCount: 1,
      getParagraphCount: () => 1,
      getPageControlLayout: () => ({
        controls: [
          { type: 'shape', secIdx: 0, paraIdx: 0, controlIdx: 1, plane: 2, zOrder: shapeZ, stableIndex: [0, 0, 0] },
          { type: 'image', secIdx: 0, paraIdx: 0, controlIdx: 2, plane: 2, zOrder: pictureZ, stableIndex: [0, 0, 1] },
        ],
      }),
      applyShapeZOrderPairs,
      setShapeProperties,
      doc: { setControlZOrderAt },
    };

    const res = applyMixedObjectZOrder(wasm, { sec: 0, ppi: 0, ci: 1, type: 'shape' }, 'front');
    expect(res).toEqual({ ok: true, moved: true });
    expect(applyShapeZOrderPairs).toHaveBeenCalledWith(0, JSON.stringify([{ ppi: 0, ci: 1, z: 6 }]));
    expect(shapeZ).toBe(6);
  });

  it('breaks tied Picture+Picture zOrder cleanly via textWrap plane separation', () => {
    const planes = [2, 2];
    const setPictureProperties = vi.fn((_sec: number, _ppi: number, ci: number, props: Record<string, unknown>) => {
      if (props.textWrap === 'InFrontOfText') planes[ci] = 4;
      else if (props.textWrap === 'Square') planes[ci] = 2;
      else if (props.textWrap === 'BehindText') planes[ci] = 0;
    });

    const wasm: ZOrderWasm = {
      pageCount: 1,
      getParagraphCount: () => 1,
      getPageControlLayout: () => ({
        controls: [
          { type: 'image', secIdx: 0, paraIdx: 0, controlIdx: 0, plane: planes[0], zOrder: 1, stableIndex: [0, 0, 0] },
          { type: 'image', secIdx: 0, paraIdx: 0, controlIdx: 1, plane: planes[1], zOrder: 1, stableIndex: [0, 0, 1] },
        ],
      }),
      setPictureProperties,
      doc: { setControlZOrderAt: vi.fn(() => JSON.stringify({ ok: true, moved: false })) },
    };

    const frontRes = applyMixedObjectZOrder(wasm, { sec: 0, ppi: 0, ci: 0, type: 'image' }, 'front');
    expect(frontRes).toEqual({ ok: true, moved: true });
    expect(planes[0]).toBe(4);

    const backRes = applyMixedObjectZOrder(wasm, { sec: 0, ppi: 0, ci: 0, type: 'image' }, 'back');
    expect(backRes).toEqual({ ok: true, moved: true });
    expect(planes[0]).toBe(2);

    const backFromSquareRes = applyMixedObjectZOrder(wasm, { sec: 0, ppi: 0, ci: 1, type: 'image' }, 'back');
    expect(backFromSquareRes).toEqual({ ok: true, moved: true });
    expect(planes[1]).toBe(0);
  });

  it('normalizes cross-plane BehindText image upward before invoking front', () => {
    let imgPlane = 0;
    let imgZ = 0;
    const setPictureProperties = vi.fn((_sec: number, _ppi: number, _ci: number, props: Record<string, unknown>) => {
      if (props.textWrap === 'Square') imgPlane = 2;
    });
    const setControlZOrderAt = vi.fn(() => {
      imgZ = 3;
      return JSON.stringify({ ok: true, moved: true });
    });

    const wasm: ZOrderWasm = {
      pageCount: 1,
      getParagraphCount: () => 1,
      getPageControlLayout: () => ({
        controls: [
          { type: 'image', secIdx: 0, paraIdx: 0, controlIdx: 0, plane: imgPlane, zOrder: imgZ, stableIndex: [0, 0, 0] },
          { type: 'table', secIdx: 0, paraIdx: 0, controlIdx: 1, plane: 2, zOrder: 1, stableIndex: [0, 0, 1] },
        ],
      }),
      setPictureProperties,
      doc: { setControlZOrderAt },
    };

    const res = applyMixedObjectZOrder(wasm, { sec: 0, ppi: 0, ci: 0, type: 'image' }, 'front');
    expect(res).toEqual({ ok: true, moved: true });
    expect(setPictureProperties).toHaveBeenCalledWith(0, 0, 0, { textWrap: 'Square' });
    expect(imgPlane).toBe(2);
    expect(imgZ).toBe(3);
  });
});
