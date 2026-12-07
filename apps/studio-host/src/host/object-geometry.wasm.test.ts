import { beforeAll, describe, expect, it, vi } from 'vitest';
import { computePictureMoveOffsets, computeSafePictureResize, type BoxPx } from './object-geometry';
import { createImageDragSession } from './object-drag-session';
import type { InteractionInputHandler, PictureObjectRefLike } from './object-interaction-types';
import {
  createBlankDocument,
  createBridgeLike,
  loadRhwp,
  makePng,
  type BridgeLike,
} from '../test-support/real-rhwp';

const IMG = () => makePng(4, 3);
const DELTAS: Record<string, [number, number]> = {
  n: [0, -20], s: [0, 20], e: [20, 0], w: [-20, 0], nw: [-20, -20], se: [20, 20], ne: [20, -20], sw: [-20, 20],
};

function insertFloating(bridge: BridgeLike, horzAlign: string, vertAlign: string): PictureObjectRefLike {
  const res = JSON.parse(bridge.doc.insertPicture(0, 0, 0, '', IMG(), 12000, 9000, 4, 3, 'png', 'pic'));
  bridge.setPictureProperties(0, res.paraIdx, res.controlIdx, {
    treatAsChar: false, vertRelTo: 'Paper', horzRelTo: 'Paper', horzAlign, vertAlign,
    horzOffset: 6000, vertOffset: 9000, textWrap: 'InFrontOfText', width: 12000, height: 9000,
  });
  return { sec: 0, ppi: res.paraIdx, ci: res.controlIdx, type: 'image', pageIndex: 0 };
}

function insertInline(bridge: BridgeLike, charOffset: number): PictureObjectRefLike {
  const res = JSON.parse(bridge.doc.insertPicture(0, 0, charOffset, '', IMG(), 12000, 9000, 4, 3, 'png', 'pic'));
  bridge.setPictureProperties(0, res.paraIdx, res.controlIdx, { treatAsChar: true });
  return { sec: 0, ppi: res.paraIdx, ci: res.controlIdx, type: 'image', pageIndex: 0 };
}

function bboxOf(bridge: BridgeLike, ref: PictureObjectRefLike): BoxPx & { pageIndex: number } {
  const ctrl = bridge.getPageControlLayout(0).controls.find(
    (c: { type: string; paraIdx: number; controlIdx: number }) =>
      c.type === 'image' && c.paraIdx === ref.ppi && c.controlIdx === ref.ci,
  );
  return { pageIndex: 0, x: ctrl.x, y: ctrl.y, w: ctrl.w, h: ctrl.h };
}

function expectedResize(box: BoxPx, dir: string, dx: number, dy: number): BoxPx {
  const next = { ...box };
  if (dir.includes('e')) next.w += dx;
  if (dir.includes('w')) { next.x += dx; next.w -= dx; }
  if (dir.includes('s')) next.h += dy;
  if (dir.includes('n')) { next.y += dy; next.h -= dy; }
  return next;
}

function expectBox(actual: BoxPx, expected: BoxPx): void {
  for (const key of ['x', 'y', 'w', 'h'] as const) {
    expect(Math.abs(actual[key] - expected[key]), `${key}: ${actual[key]} vs ${expected[key]}`).toBeLessThan(0.6);
  }
}

function makeInputHandler(bridge: BridgeLike): InteractionInputHandler {
  const ih: InteractionInputHandler = {
    wasm: bridge as unknown as Record<string, unknown>,
    viewportManager: { getZoom: () => 1 },
    getObjectProperties: (ref) => bridge.getPictureProperties(ref.sec, ref.ppi, ref.ci),
    findPictureBbox: (ref) => bboxOf(bridge, ref),
    renderPictureObjectSelection: vi.fn(),
    executeOperation: vi.fn((desc: Record<string, unknown>) => {
      (desc.operation as (wasm: unknown) => unknown)(bridge);
    }),
  };
  return ih;
}

describe('picture geometry against the real rhwp engine', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  const alignments: Array<[string, string]> = [
    ['Left', 'Top'], ['Center', 'Center'], ['Right', 'Bottom'], ['Inside', 'Inside'], ['Outside', 'Outside'],
  ];

  it.each(alignments)('resizes from every handle with %s/%s alignment keeping the opposite edge fixed', (horz, vert) => {
    for (const [dir, [dx, dy]] of Object.entries(DELTAS)) {
      const bridge = createBridgeLike(createBlankDocument());
      bridge.doc.insertText(0, 0, 0, 'Hello');
      const ref = insertFloating(bridge, horz, vert);
      const before = bboxOf(bridge, ref);
      const props = bridge.getPictureProperties(0, ref.ppi, ref.ci);
      const res = computeSafePictureResize({
        dir, bbox: before, startClientX: 500, startClientY: 500, clientX: 500 + dx, clientY: 500 + dy, zoom: 1,
        horzAlign: props.horzAlign, vertAlign: props.vertAlign,
        origWidthHwp: props.width, origHeightHwp: props.height,
        origHorzOffset: props.horzOffset, origVertOffset: props.vertOffset,
      });
      bridge.setPictureProperties(0, ref.ppi, ref.ci, {
        width: res.widthHwp, height: res.heightHwp, horzOffset: res.horzOffset, vertOffset: res.vertOffset,
      });
      expectBox(bboxOf(bridge, ref), expectedResize(before, dir, dx, dy));
    }
  });

  it.each(alignments)('moves a %s/%s aligned picture by exactly the pointer delta', (horz, vert) => {
    const bridge = createBridgeLike(createBlankDocument());
    const ref = insertFloating(bridge, horz, vert);
    const before = bboxOf(bridge, ref);
    const props = bridge.getPictureProperties(0, ref.ppi, ref.ci);
    const res = computePictureMoveOffsets({
      bbox: before, deltaClientX: 60, deltaClientY: -24, zoom: 2,
      horzAlign: props.horzAlign, vertAlign: props.vertAlign,
      origHorzOffset: props.horzOffset, origVertOffset: props.vertOffset,
    });
    bridge.setPictureProperties(0, ref.ppi, ref.ci, { horzOffset: res.horzOffset, vertOffset: res.vertOffset });
    expectBox(bboxOf(bridge, ref), { ...before, x: before.x + 30, y: before.y - 12 });
  });

  it('keeps a moved picture on the paper', () => {
    const bridge = createBridgeLike(createBlankDocument());
    const ref = insertFloating(bridge, 'Left', 'Top');
    const before = bboxOf(bridge, ref);
    const page = bridge.getPageInfo(0);
    const res = computePictureMoveOffsets({
      bbox: before, deltaClientX: -5000, deltaClientY: 99999, zoom: 1,
      origHorzOffset: 6000, origVertOffset: 9000, page,
    });
    bridge.setPictureProperties(0, ref.ppi, ref.ci, { horzOffset: res.horzOffset, vertOffset: res.vertOffset });
    const after = bboxOf(bridge, ref);
    expect(after.x).toBeCloseTo(0, 0);
    expect(after.y + after.h).toBeCloseTo(page.height, 0);
  });

  it('turns a dragged inline picture into a floating one in place without moving its neighbour', () => {
    const bridge = createBridgeLike(createBlankDocument());
    bridge.doc.insertText(0, 0, 0, 'Line one text here');
    const a = insertInline(bridge, 4);
    const b = insertInline(bridge, 8);
    const a0 = bboxOf(bridge, a);
    const b0 = bboxOf(bridge, b);
    const ih = makeInputHandler(bridge);
    const props = bridge.getPictureProperties(0, a.ppi, a.ci);

    const resize = createImageDragSession({ ih, emitChanged: vi.fn(), allowInlineFloat: true }, {
      kind: 'resize', dir: 'n', ref: a, bbox: a0, props, startX: 300, startY: 300,
    });
    resize.update(300, 280);
    resize.finish(300, 280);

    expect(ih.executeOperation).toHaveBeenCalledTimes(1);
    expect(bridge.getPictureProperties(0, a.ppi, a.ci).treatAsChar).toBe(false);
    expect(bridge.getPictureProperties(0, a.ppi, a.ci).allowOverlap).toBe(true);
    expect(bridge.getPictureProperties(0, b.ppi, b.ci).allowOverlap).toBe(true);
    expectBox(bboxOf(bridge, a), { ...a0, y: a0.y - 20, h: a0.h + 20 });
    expectBox(bboxOf(bridge, b), b0);

    const a1 = bboxOf(bridge, a);
    const move = createImageDragSession({ ih, emitChanged: vi.fn(), allowInlineFloat: true }, {
      kind: 'move', dir: '', ref: a, bbox: a1, props: bridge.getPictureProperties(0, a.ppi, a.ci), startX: 10, startY: 10,
    });
    move.update(40, 50);
    move.finish(40, 50);
    expectBox(bboxOf(bridge, a), { ...a1, x: a1.x + 30, y: a1.y + 40 });
    expectBox(bboxOf(bridge, b), b0);
  });

  it('restores the inline picture exactly when the gesture is cancelled', () => {
    const bridge = createBridgeLike(createBlankDocument());
    const a = insertInline(bridge, 0);
    const before = bridge.getPictureProperties(0, a.ppi, a.ci);
    const a0 = bboxOf(bridge, a);
    const ih = makeInputHandler(bridge);
    const session = createImageDragSession({ ih, emitChanged: vi.fn(), allowInlineFloat: true }, {
      kind: 'move', dir: '', ref: a, bbox: a0, props: before, startX: 0, startY: 0,
    });
    session.update(50, 50);
    expect(bridge.getPictureProperties(0, a.ppi, a.ci).treatAsChar).toBe(false);
    session.cancel();
    expect(bridge.getPictureProperties(0, a.ppi, a.ci)).toEqual(before);
    expect(ih.executeOperation).not.toHaveBeenCalled();
    expectBox(bboxOf(bridge, a), a0);
  });
});
