import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  computeSafePictureResize,
  mountObjectInteractionController,
  resolveObjectHoverCursor,
  resolveRotatedResizeCursor,
  type InteractionInputHandler,
} from './object-interaction-controller';

function rect(left: number, top: number, width: number, height: number): DOMRect {
  return {
    x: left,
    y: top,
    left,
    top,
    right: left + width,
    bottom: top + height,
    width,
    height,
    toJSON: () => ({}),
  } as DOMRect;
}

function createEmitter() {
  const listeners = new Map<string, Set<(ev: Record<string, unknown>) => void>>();
  return {
    style: { cursor: '' },
    addEventListener(type: string, fn: (ev: Record<string, unknown>) => void) {
      let set = listeners.get(type);
      if (!set) {
        set = new Set();
        listeners.set(type, set);
      }
      set.add(fn);
    },
    removeEventListener(type: string, fn: (ev: Record<string, unknown>) => void) {
      listeners.get(type)?.delete(fn);
    },
    dispatchEvent(ev: Record<string, unknown>) {
      listeners.get(String(ev.type))?.forEach((fn) => fn(ev));
      return true;
    },
  };
}

function setupContainer(width = 800, height = 1000) {
  const doc = createEmitter();
  const container = createEmitter() as ReturnType<typeof createEmitter> & {
    ownerDocument: unknown;
    querySelector: (sel: string) => unknown;
  };
  const sc = {
    clientWidth: width,
    getBoundingClientRect: () => rect(0, 0, width, height),
  };
  container.ownerDocument = doc;
  container.querySelector = (sel: string) => (sel === '#scroll-content' ? sc : null);
  return { doc, container };
}

describe('object-interaction-controller', () => {
  afterEach(() => {
    vi.restoreAllMocks();
  });

  it('rotates resize cursors in 45-degree steps', () => {
    expect(resolveRotatedResizeCursor('n', 0)).toBe('ns-resize');
    expect(resolveRotatedResizeCursor('n', 45)).toBe('nesw-resize');
    expect(resolveRotatedResizeCursor('n', 90)).toBe('ew-resize');
    expect(resolveRotatedResizeCursor('nw', 90)).toBe('nesw-resize');
    expect(resolveRotatedResizeCursor('rotate', 90)).toBe('grab');
  });

  it('prevents negative crossover flip and respects vertAlign Bottom and horzAlign Right', () => {
    const upward = computeSafePictureResize({
      dir: 'n',
      bbox: { x: 100, y: 200, w: 80, h: 60 },
      startClientX: 140,
      startClientY: 200,
      clientX: 140,
      clientY: 170,
      zoom: 1,
      rotationAngle: 0,
      horzAlign: 'Left',
      vertAlign: 'Top',
      origWidthHwp: 6000,
      origHeightHwp: 4500,
      origHorzOffset: 7500,
      origVertOffset: 15000,
    });
    expect(upward.bbox).toEqual({ x: 100, y: 170, width: 80, height: 90 });
    expect(upward.widthHwp).toBe(6000);
    expect(upward.heightHwp).toBe(6750);
    expect(upward.vertOffset).toBe(15000 - 30 * 75);

    const flippedPastBottom = computeSafePictureResize({
      dir: 'n',
      bbox: { x: 100, y: 200, w: 80, h: 60 },
      startClientX: 140,
      startClientY: 200,
      clientX: 140,
      clientY: 320,
      zoom: 1,
      rotationAngle: 0,
      horzAlign: 'Left',
      vertAlign: 'Top',
      origWidthHwp: 6000,
      origHeightHwp: 4500,
      origHorzOffset: 7500,
      origVertOffset: 15000,
    });
    expect(flippedPastBottom.bbox.height).toBe(8);
    expect(flippedPastBottom.bbox.y).toBe(252);

    const bottomRightAligned = computeSafePictureResize({
      dir: 'nw',
      bbox: { x: 100, y: 200, w: 80, h: 60 },
      startClientX: 100,
      startClientY: 200,
      clientX: 80,
      clientY: 180,
      zoom: 1,
      horzAlign: 'Right',
      vertAlign: 'Bottom',
      origWidthHwp: 6000,
      origHeightHwp: 4500,
      origHorzOffset: 1000,
      origVertOffset: 2000,
    });
    // Right/Bottom offsets are measured from the far edges, which a north-west drag keeps fixed.
    expect(bottomRightAligned.bbox).toEqual({ x: 80, y: 180, width: 100, height: 80 });
    expect(bottomRightAligned.horzOffset).toBe(1000);
    expect(bottomRightAligned.vertOffset).toBe(2000);

    const bottomRightSouthEast = computeSafePictureResize({
      dir: 'se',
      bbox: { x: 100, y: 200, w: 80, h: 60 },
      startClientX: 180,
      startClientY: 260,
      clientX: 200,
      clientY: 290,
      zoom: 1,
      horzAlign: 'Right',
      vertAlign: 'Outside',
      origWidthHwp: 6000,
      origHeightHwp: 4500,
      origHorzOffset: 1000,
      origVertOffset: 2000,
    });
    expect(bottomRightSouthEast.horzOffset).toBe(1000 - 20 * 75);
    expect(bottomRightSouthEast.vertOffset).toBe(2000 - 30 * 75);

    const centered = computeSafePictureResize({
      dir: 'e',
      bbox: { x: 100, y: 200, w: 80, h: 60 },
      startClientX: 180,
      startClientY: 230,
      clientX: 200,
      clientY: 230,
      zoom: 1,
      horzAlign: 'Center',
      vertAlign: 'Top',
      origWidthHwp: 6000,
      origHeightHwp: 4500,
      origHorzOffset: 0,
      origVertOffset: 0,
    });
    expect(centered.horzOffset).toBe(10 * 75);

    const inlinePic = computeSafePictureResize({
      dir: 'n',
      bbox: { x: 50, y: 80, w: 40, h: 40 },
      startClientX: 70,
      startClientY: 80,
      clientX: 70,
      clientY: 60,
      zoom: 1,
      treatAsChar: true,
      origWidthHwp: 3000,
      origHeightHwp: 3000,
      origHorzOffset: 0,
      origVertOffset: 0,
    });
    expect(inlinePic.bbox.y).toBe(80);
    expect(inlinePic.vertOffset).toBe(0);
    expect(inlinePic.heightHwp).toBe(60 * 75);
  });

  it('syncs rotated image handle cursors synchronously on mousedown, across document, and after mouseup', () => {
    const { doc, container } = setupContainer(800, 1000);
    let handleAtPoint: string | null = 'nw';
    let imageProps = {
      width: 7500,
      height: 7500,
      horzOffset: 7500,
      vertOffset: 7500,
      rotationAngle: 90,
      treatAsChar: false,
      horzAlign: 'Left',
      vertAlign: 'Top',
    };
    const otherImageProps = { horzOffset: 3000, vertOffset: 3000, width: 3000, height: 3000 };

    const docSentinel = { id: 'doc' };
    const setPicturePropertiesSpy = vi.fn();
    const wasmObj = {
      doc: docSentinel,
      setPictureProperties(sec: number, ppi: number, ci: number, props: Record<string, unknown>) {
        expect((this as { doc?: unknown }).doc).toBe(docSentinel);
        setPicturePropertiesSpy(sec, ppi, ci, props);
        if (ci === 0) imageProps = { ...imageProps, ...props };
      },
    };
    const setPictureProperties = setPicturePropertiesSpy;

    const ih: InteractionInputHandler = {
      wasm: wasmObj,
      cursor: {
        getPosition: () => ({ sectionIndex: 0, paragraphIndex: 0, charOffset: 0 }),
        isInPictureObjectSelection: () => true,
        isMultiPictureSelection: () => false,
        getSelectedPictureRef: () => ({ sec: 0, ppi: 0, ci: 0, type: 'image', pageIndex: 0 }),
      },
      viewportManager: { getZoom: () => 1 },
      virtualScroll: { getPageAtPoint: () => 0, getPageLeftResolved: () => 0, getPageOffset: () => 0 },
      pictureObjectRenderer: {
        getHandleAtPoint: () => handleAtPoint,
        renderDragPreview: vi.fn(),
        clearDragPreview: vi.fn(),
      },
      getObjectProperties: () => imageProps,
      findPictureBbox: () => ({ pageIndex: 0, x: 100, y: 100, w: 100, h: 100 }),
      renderPictureObjectSelection: vi.fn(),
      executeOperation: vi.fn((desc: { operation?: (wasm: unknown) => void }) => {
        desc.operation?.(ih.wasm);
      }),
    };
    const eventBus = { emit: vi.fn(), on: () => () => {} };

    const unmount = mountObjectInteractionController(container as unknown as HTMLElement, ih, eventBus);

    expect(resolveObjectHoverCursor(ih, container as unknown as HTMLElement, 100, 100)).toBe('nesw-resize');

    handleAtPoint = null;
    container.dispatchEvent({ type: 'mousemove', clientX: 140, clientY: 140 });
    expect(container.style.cursor).toBe('move');

    handleAtPoint = 'se';
    container.dispatchEvent({
      type: 'mousedown',
      button: 0,
      clientX: 200,
      clientY: 200,
      preventDefault: vi.fn(),
      stopImmediatePropagation: vi.fn(),
    });
    expect(container.style.cursor).toBe('nesw-resize');

    const dragMove = { type: 'mousemove', clientX: 240, clientY: 240, stopPropagation: vi.fn() };
    doc.dispatchEvent(dragMove);
    // Upstream hover logic sits on the container and must not see drag moves.
    expect(dragMove.stopPropagation).toHaveBeenCalled();
    expect(container.style.cursor).toBe('nesw-resize');
    doc.dispatchEvent({ type: 'mouseup', clientX: 240, clientY: 240 });

    expect(setPictureProperties).toHaveBeenCalled();
    for (const call of setPictureProperties.mock.calls) {
      expect(call[2]).toBe(0);
    }
    expect(otherImageProps).toEqual({ horzOffset: 3000, vertOffset: 3000, width: 3000, height: 3000 });
    expect(ih.executeOperation).toHaveBeenCalledWith(expect.objectContaining({ operationType: 'resizeObject' }));

    handleAtPoint = null;
    container.dispatchEvent({ type: 'mousemove', clientX: 150, clientY: 150 });
    expect(container.style.cursor).toBe('move');

    unmount();
  });

  it('starts a touch resize only after the finger moves, without cancelling touchstart', () => {
    const { container } = setupContainer(412, 900);
    const setPictureProperties = vi.fn();
    const ih: InteractionInputHandler = {
      wasm: { setPictureProperties },
      cursor: {
        getPosition: () => ({ sectionIndex: 0, paragraphIndex: 0, charOffset: 0 }),
        isInPictureObjectSelection: () => true,
        isMultiPictureSelection: () => false,
        getSelectedPictureRef: () => ({ sec: 0, ppi: 0, ci: 0, type: 'image', pageIndex: 0 }),
      },
      viewportManager: { getZoom: () => 1 },
      virtualScroll: { getPageAtPoint: () => 0, getPageLeftResolved: () => 0, getPageOffset: () => 0 },
      pictureObjectRenderer: { renderDragPreview: vi.fn(), clearDragPreview: vi.fn() },
      getObjectProperties: () => ({ width: 7500, height: 7500, horzOffset: 7500, vertOffset: 7500 }),
      findPictureBbox: () => ({ pageIndex: 0, x: 100, y: 200, w: 100, h: 100 }),
      renderPictureObjectSelection: vi.fn(),
      executeOperation: vi.fn((desc: { operation?: (wasm: unknown) => void }) => desc.operation?.(ih.wasm)),
    };

    const unmount = mountObjectInteractionController(container as unknown as HTMLElement, ih, { emit: vi.fn() }, {
      allowInlineFloat: true,
    });

    const touchStart = { type: 'touchstart', touches: [{ clientX: 150, clientY: 204 }], preventDefault: vi.fn() };
    container.dispatchEvent(touchStart);
    // Long press / context menu must keep working: touchstart is never cancelled.
    expect(touchStart.preventDefault).not.toHaveBeenCalled();

    const insideSlop = { type: 'touchmove', cancelable: true, touches: [{ clientX: 150, clientY: 200 }], preventDefault: vi.fn() };
    container.dispatchEvent(insideSlop);
    expect(insideSlop.preventDefault).not.toHaveBeenCalled();
    expect(setPictureProperties).not.toHaveBeenCalled();

    const pastSlop = { type: 'touchmove', cancelable: true, touches: [{ clientX: 150, clientY: 164 }], preventDefault: vi.fn() };
    container.dispatchEvent(pastSlop);
    expect(pastSlop.preventDefault).toHaveBeenCalled();
    container.dispatchEvent({
      type: 'touchend',
      cancelable: true,
      changedTouches: [{ clientX: 150, clientY: 164 }],
      preventDefault: vi.fn(),
    });

    expect(ih.executeOperation).toHaveBeenCalledWith(expect.objectContaining({ operationType: 'resizeObject' }));
    const lastCallProps = setPictureProperties.mock.calls.at(-1)?.[3] as Record<string, number>;
    expect(lastCallProps.height).toBe(140 * 75);
    expect(lastCallProps.vertOffset).toBe(7500 - 40 * 75);
    for (const call of setPictureProperties.mock.calls) expect(call[2]).toBe(0);

    unmount();
  });

  it('does not start a touch drag while the browser owns the gesture', () => {
    const { container } = setupContainer(412, 900);
    const setPictureProperties = vi.fn();
    const ih: InteractionInputHandler = {
      wasm: { setPictureProperties },
      cursor: {
        isInPictureObjectSelection: () => true,
        isMultiPictureSelection: () => false,
        getSelectedPictureRef: () => ({ sec: 0, ppi: 0, ci: 0, type: 'image', pageIndex: 0 }),
      },
      viewportManager: { getZoom: () => 1 },
      virtualScroll: { getPageAtPoint: () => 0, getPageLeftResolved: () => 0, getPageOffset: () => 0 },
      getObjectProperties: () => ({ width: 7500, height: 7500, horzOffset: 7500, vertOffset: 7500 }),
      findPictureBbox: () => ({ pageIndex: 0, x: 100, y: 200, w: 100, h: 100 }),
      executeOperation: vi.fn(),
    };
    const unmount = mountObjectInteractionController(container as unknown as HTMLElement, ih, { emit: vi.fn() });
    container.dispatchEvent({ type: 'touchstart', touches: [{ clientX: 150, clientY: 250 }], preventDefault: vi.fn() });
    const scrolling = { type: 'touchmove', cancelable: false, touches: [{ clientX: 150, clientY: 290 }], preventDefault: vi.fn() };
    container.dispatchEvent(scrolling);
    container.dispatchEvent({ type: 'touchend', changedTouches: [{ clientX: 150, clientY: 290 }], preventDefault: vi.fn() });
    expect(scrolling.preventDefault).not.toHaveBeenCalled();
    expect(setPictureProperties).not.toHaveBeenCalled();
    expect(ih.executeOperation).not.toHaveBeenCalled();
    unmount();
  });
});
