import { beforeAll, describe, expect, it } from 'vitest';
import { applyMixedObjectZOrder, computeParaInList, type ZOrderWasm } from './z-order';
import {
  desiredOrder,
  paintsAtPageLevel,
  planBlockRelocations,
  planClassReorder,
  type ArrangeItem,
  type ArrangeOperation,
} from './z-order-plan';
import {
  createBlankDocument,
  createBridgeLike,
  loadRhwp,
  makePng,
  type BridgeLike,
} from '../test-support/real-rhwp';

type Obj = { name: string; type: 'image' | 'shape' | 'table'; ppi: number; ci: number };
type LayoutCtrl = {
  type: string; x: number; y: number; w: number; h: number; paraIdx: number; controlIdx: number;
  plane: number; zOrder: number; wrap?: string; cellPath?: unknown[];
};

const OPS: ArrangeOperation[] = ['front', 'forward', 'backward', 'back'];

function addPicture(bridge: BridgeLike, x: number, y: number, charOffset = 2, textWrap = 'Square'): Obj {
  const res = JSON.parse(bridge.doc.insertPicture(0, 0, charOffset, '', makePng(4, 3), 12000, 9000, 4, 3, 'png', 'p'));
  bridge.setPictureProperties(0, res.paraIdx, res.controlIdx, {
    treatAsChar: false, vertRelTo: 'Paper', horzRelTo: 'Paper', vertAlign: 'Top', horzAlign: 'Left',
    textWrap, allowOverlap: true, horzOffset: x, vertOffset: y, width: 12000, height: 9000,
  });
  return { name: '', type: 'image', ppi: res.paraIdx, ci: res.controlIdx };
}

function addShape(bridge: BridgeLike, x: number, y: number, charOffset = 4, textWrap = 'Square'): Obj {
  const res = JSON.parse(bridge.doc.createShapeControl(JSON.stringify({
    sectionIdx: 0, paraIdx: 0, charOffset, width: 12000, height: 9000,
    horzOffset: x, vertOffset: y, treatAsChar: false, textWrap,
  })));
  return { name: '', type: 'shape', ppi: res.paraIdx, ci: res.controlIdx };
}

function addTable(bridge: BridgeLike, x: number, y: number, textWrap = 'InFrontOfText'): Obj {
  const res = JSON.parse(bridge.doc.createTable(0, 0, 0, 2, 2));
  bridge.setTableProperties(0, res.paraIdx, res.controlIdx, {
    treatAsChar: false, vertRelTo: 'Paper', horzRelTo: 'Paper', vertAlign: 'Top', horzAlign: 'Left',
    textWrap, horzOffset: x, vertOffset: y,
  });
  return { name: '', type: 'table', ppi: res.paraIdx, ci: res.controlIdx };
}

function controls(bridge: BridgeLike): LayoutCtrl[] {
  return (bridge.getPageControlLayout(0).controls as LayoutCtrl[]).filter((c) => !c.cellPath?.length);
}

/** Paint order of the named objects, read from the rendered layer tree (bottom first). */
function paintOrder(bridge: BridgeLike, objs: Obj[]): string[] {
  const boxes = controls(bridge);
  const ops: Array<{ x: number; y: number }> = [];
  const walk = (node: Record<string, unknown> | undefined) => {
    if (!node || typeof node !== 'object') return;
    for (const op of (node.ops as Array<{ type: string; bbox?: { x: number; y: number } }>) ?? []) {
      if (op.bbox && op.type !== 'textRun' && op.type !== 'pageBackground') ops.push(op.bbox);
    }
    walk(node.child as Record<string, unknown> | undefined);
    for (const child of (node.children as Array<Record<string, unknown>>) ?? []) walk(child);
  };
  walk(JSON.parse(bridge.doc.getPageLayerTree(0)).root);
  const firstOp = (obj: Obj) => {
    const box = boxes.find((c) => c.paraIdx === obj.ppi && c.controlIdx === obj.ci)!;
    return ops.findIndex((op) => Math.abs(op.x - box.x) < 1 && Math.abs(op.y - box.y) < 1);
  };
  return objs.map((o) => ({ name: o.name, at: firstOp(o) })).sort((a, b) => a.at - b.at).map((o) => o.name);
}

function wraps(bridge: BridgeLike): string[] {
  return controls(bridge).map((c) => `${c.type}:${c.wrap}:${Math.round(c.x)},${Math.round(c.y)}`).sort();
}

function arrange(bridge: BridgeLike, objs: Obj[], name: string, op: ArrangeOperation) {
  const obj = objs.find((o) => o.name === name)!;
  const result = applyMixedObjectZOrder(bridge as unknown as ZOrderWasm, {
    sec: 0, ppi: obj.ppi, ci: obj.ci, type: obj.type, pageIndex: 0,
  }, op);
  // Re-anchoring shifts control indices: re-identify every object by its unchanged position.
  return result;
}

function reidentify(bridge: BridgeLike, objs: Obj[], positions: Map<string, string>): void {
  for (const c of controls(bridge)) {
    const name = positions.get(`${Math.round(c.x)},${Math.round(c.y)}`);
    const obj = objs.find((o) => o.name === name);
    if (obj) { obj.ppi = c.paraIdx; obj.ci = c.controlIdx; }
  }
}

function expectedAfter(order: string[], name: string, op: ArrangeOperation): string[] {
  const items = order.map((n) => ({ key: n }) as ArrangeItem);
  return (desiredOrder(items, name, op) ?? items).map((i) => i.key);
}

type Build = (bridge: BridgeLike) => Obj[];

function runEveryOperation(build: Build): void {
  for (const op of OPS) {
    const names = build(createBridgeLike(createBlankDocument())).map((o) => o.name);
    for (const name of names) {
      const bridge = createBridgeLike(createBlankDocument());
      bridge.doc.insertText(0, 0, 0, 'Arrange test paragraph');
      const objs = build(bridge);
      const positions = new Map(controls(bridge).map((c) => {
        const obj = objs.find((o) => o.ppi === c.paraIdx && o.ci === c.controlIdx)!;
        return [`${Math.round(c.x)},${Math.round(c.y)}`, obj.name] as const;
      }));
      const before = paintOrder(bridge, objs);
      const wrapsBefore = wraps(bridge);
      const result = arrange(bridge, objs, name, op);
      reidentify(bridge, objs, positions);
      const label = `${op} ${name} from [${before.join(' ')}]`;
      expect(result.ok, `${label}: ${JSON.stringify(result)}`).toBe(true);
      expect(paintOrder(bridge, objs), label).toEqual(expectedAfter(before, name, op));
      expect(wraps(bridge), `${label} keeps wrap and position`).toEqual(wrapsBefore);
    }
  }
}

function named(objs: Obj[], ...names: string[]): Obj[] {
  return objs.map((o, i) => ({ ...o, name: names[i] }));
}

describe('mixed z-order against the real rhwp engine', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('computes section-flattened paraInList offsets', () => {
    const wasm = { getParagraphCount: (sec: number) => [3, 5, 2][sec] ?? 0 };
    expect(computeParaInList(wasm, 0, 2)).toBe(2);
    expect(computeParaInList(wasm, 2, 1)).toBe(9);
  });

  it('orders two pictures that share a zOrder (picture + picture)', () => {
    runEveryOperation((b) => named([addPicture(b, 10000, 10000), addPicture(b, 14000, 14000)], 'A', 'B'));
  });

  it('orders pictures and a shape together (picture + shape)', () => {
    runEveryOperation((b) => named([addPicture(b, 10000, 10000), addShape(b, 14000, 14000)], 'A', 'S'));
  });

  it('orders two shapes (shape + shape)', () => {
    runEveryOperation((b) => named([addShape(b, 10000, 10000), addShape(b, 14000, 14000)], 'S1', 'S2'));
  });

  it('orders two tied pictures and a shape in any combination', () => {
    runEveryOperation((b) => named(
      [addPicture(b, 10000, 10000), addPicture(b, 12000, 12000), addShape(b, 14000, 14000)], 'A', 'B', 'S',
    ));
  });

  it('orders pictures anchored at the same text position as a shape', () => {
    runEveryOperation((b) => named(
      [addShape(b, 9000, 9000, 6), addPicture(b, 11000, 11000, 6), addPicture(b, 13000, 13000, 6), addShape(b, 15000, 15000, 6)],
      'S1', 'A', 'B', 'S2',
    ));
  });

  it('orders a floating (in front of text) table with pictures and a shape', () => {
    runEveryOperation((b) => {
      const t = addTable(b, 9000, 9000);
      const front = 'InFrontOfText';
      return named([t, addPicture(b, 11000, 11000, 2, front), addShape(b, 13000, 13000, 4, front)], 'T', 'A', 'S');
    });
  });

  it('reports inline pictures and flow tables, and pins flow pictures to paper to reorder them', () => {
    const bridge = createBridgeLike(createBlankDocument());
    bridge.doc.insertText(0, 0, 0, 'Arrange test paragraph');
    const table = addTable(bridge, 9000, 9000, 'Square');
    const flowPic = addPicture(bridge, 11000, 11000, 2);
    bridge.setPictureProperties(0, flowPic.ppi, flowPic.ci, { vertRelTo: 'Para', horzRelTo: 'Column' });
    const paperPic = addPicture(bridge, 13000, 13000, 4);
    const inline = JSON.parse(bridge.doc.insertPicture(0, 0, 6, '', makePng(4, 3), 6000, 4500, 4, 3, 'png', 'p'));
    bridge.setPictureProperties(0, inline.paraIdx, inline.controlIdx, { treatAsChar: true });
    const wasm = bridge as unknown as ZOrderWasm;
    const run = (o: { ppi: number; ci: number; type: string }, op: ArrangeOperation = 'front') =>
      applyMixedObjectZOrder(wasm, { sec: 0, pageIndex: 0, ...o }, op);

    expect(run(table).reason).toBe('flow');
    expect(run({ type: 'image', ppi: inline.paraIdx, ci: inline.controlIdx }).reason).toBe('inline');

    const positions = new Map(
      [
        { obj: flowPic, name: 'FlowPic' },
        { obj: paperPic, name: 'PaperPic' },
      ].map(({ obj, name }) => {
        const c = controls(bridge).find((x) => x.paraIdx === obj.ppi && x.controlIdx === obj.ci)!;
        return [`${Math.round(c.x)},${Math.round(c.y)}`, name] as const;
      }),
    );

    const flowResult = run(flowPic, 'front');
    expect(flowResult.ok).toBe(true);
    const objs = named([flowPic, paperPic], 'FlowPic', 'PaperPic');
    reidentify(bridge, objs, positions);
    const relocatedFlow = objs[0];
    const afterProps = bridge.getPictureProperties(0, relocatedFlow.ppi, relocatedFlow.ci);
    expect(afterProps.vertRelTo).toBe('Paper');
    expect(afterProps.horzRelTo).toBe('Paper');
    expect(paintOrder(bridge, objs)).toEqual(['PaperPic', 'FlowPic']);
  });

  it('knows which objects the engine stacks at page level', () => {
    const at = (kind: 'picture' | 'shape' | 'table', vertRelTo: string, horzRelTo: string, textWrap = 'Square') =>
      paintsAtPageLevel(kind, { vertRelTo, horzRelTo, textWrap });
    expect([at('picture', 'Paper', 'Paper'), at('picture', 'Page', 'Page'), at('picture', 'Paper', 'Column'), at('picture', 'Para', 'Paper')])
      .toEqual([true, true, false, false]);
    expect([at('shape', 'Paper', 'Column'), at('shape', 'Para', 'Paper'), at('shape', 'Para', 'Column')]).toEqual([true, true, false]);
    expect([at('table', 'Paper', 'Paper', 'Square'), at('table', 'Paper', 'Paper', 'TopAndBottom'), at('table', 'Para', 'Column', 'BehindText'), at('table', 'Para', 'Column', 'InFrontOfText')])
      .toEqual([false, false, true, true]);
  });

  it('keeps applying repeated commands (front after back after forward)', () => {
    const bridge = createBridgeLike(createBlankDocument());
    bridge.doc.insertText(0, 0, 0, 'Arrange test paragraph');
    const objs = named([addPicture(bridge, 10000, 10000), addShape(bridge, 12000, 12000), addPicture(bridge, 14000, 14000, 6)], 'A', 'S', 'B');
    const positions = new Map(objs.map((o) => {
      const c = controls(bridge).find((x) => x.paraIdx === o.ppi && x.controlIdx === o.ci)!;
      return [`${Math.round(c.x)},${Math.round(c.y)}`, o.name] as const;
    }));
    const steps: Array<[string, ArrangeOperation]> = [['A', 'front'], ['B', 'back'], ['S', 'forward'], ['A', 'backward'], ['B', 'front']];
    for (const [name, op] of steps) {
      const before = paintOrder(bridge, objs);
      expect(arrange(bridge, objs, name, op).ok).toBe(true);
      reidentify(bridge, objs, positions);
      expect(paintOrder(bridge, objs), `${op} ${name}`).toEqual(expectedAfter(before, name, op));
    }
  });

  it('reorders a Square picture and an InFrontOfText shape across textWrap planes', () => {
    const ops: ArrangeOperation[] = ['front', 'forward', 'backward', 'back'];
    for (const op of ops) {
      const bridge = createBridgeLike(createBlankDocument());
      bridge.doc.insertText(0, 0, 0, 'Arrange cross-plane test');
      const a = addPicture(bridge, 10000, 10000, 2, 'Square');
      const s = addShape(bridge, 14000, 14000, 4, 'InFrontOfText');
      const objs = named([a, s], 'Pic', 'Shape');
      const positions = new Map(controls(bridge).map((c) => {
        const obj = objs.find((o) => o.ppi === c.paraIdx && o.ci === c.controlIdx)!;
        return [`${Math.round(c.x)},${Math.round(c.y)}`, obj.name] as const;
      }));
      const targetName = op === 'front' || op === 'forward' ? 'Pic' : 'Shape';
      const before = paintOrder(bridge, objs);
      expect(before).toEqual(['Pic', 'Shape']);
      const result = arrange(bridge, objs, targetName, op);
      reidentify(bridge, objs, positions);
      expect(result.ok, `${op} on ${targetName}: ${JSON.stringify(result)}`).toBe(true);
      expect(paintOrder(bridge, objs), `${op} ${targetName}`).toEqual(['Shape', 'Pic']);
    }
  });
});

describe('z-order planning', () => {
  const item = (key: string, kind: ArrangeItem['kind'], z: number, para: number, ci: number, pos: number): ArrangeItem =>
    ({ key, kind, z, para, ci, pos, plane: 2, paperRelative: true });

  it('reorders zOrder classes with the fewest calls and refuses to split a class', () => {
    const t0 = item('T', 'table', 0, 0, 2, 0);
    const p1 = item('P', 'picture', 1, 0, 3, 0);
    const q1 = item('Q', 'picture', 1, 0, 4, 0);
    expect(planClassReorder([t0, p1, q1])).toEqual([]);
    expect(planClassReorder([p1, q1, t0])).toEqual([{ key: 'T', mode: 'front' }]);
    expect(planClassReorder([p1, t0, q1])).toBeNull();
  });

  it('re-anchors pictures before the first fixed object when needed', () => {
    const s = item('S', 'shape', 1, 0, 2, 5);
    const a = item('A', 'picture', 1, 0, 3, 5);
    expect(planBlockRelocations([a, s])).toEqual([{ key: 'A', para: 0, pos: 4 }]);
    expect(planBlockRelocations([s, a])).toEqual([]);
  });
});
