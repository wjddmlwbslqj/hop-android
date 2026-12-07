/**
 * HOP-owned move/resize for a single selected picture (mouse and touch).
 *
 * Upstream drags operate on the whole selection and re-run hover logic on every mousemove, which
 * made other pictures move and swapped the resize cursor for "move" mid-drag. This controller
 * takes over single-picture gestures, keeps the active function's cursor pinned for the whole
 * drag, and leaves every other interaction (shapes, multi-select, rotation) to upstream.
 */
import '../styles/object-interaction.css';
import { detectDesktopPlatform } from '../core/platform';
import { isPointInsideBbox } from './object-geometry';
import { createImageDragSession, type DragSession, type DragSpec } from './object-drag-session';
import {
  getPointerCoords,
  getTouchHandleAtPoint,
  lockDragCursor,
  resolveObjectHoverCursor,
  unlockDragCursor,
} from './object-pointer';
import { mountTouchGestures } from './object-touch-gesture';
import {
  isTopLevelBodyRef,
  safeGetProps,
  type InteractionInputHandler,
} from './object-interaction-types';

export { computeSafePictureResize, resolveRotatedResizeCursor } from './object-geometry';
export type { SafeResizeParams, SafeResizeResult } from './object-geometry';
export { resolveObjectHoverCursor } from './object-pointer';
export type {
  InteractionInputHandler,
  ObjectPropsLike,
  PictureBboxLike,
  PictureObjectRefLike,
} from './object-interaction-types';

const RESIZE_DIRS = new Set(['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']);

type InteractionEventBus = {
  emit: (event: string, ...args: unknown[]) => void;
  on?: (event: string, fn: () => void) => () => void;
};

export interface ObjectInteractionOptions {
  /** Convert inline pictures to floating ones when they are dragged (default: Android only). */
  allowInlineFloat?: boolean;
}

function selectedSingleImage(ih: InteractionInputHandler) {
  if (!ih.cursor?.isInPictureObjectSelection?.() || ih.cursor?.isMultiPictureSelection?.()) return null;
  const ref = ih.cursor?.getSelectedPictureRef?.() ?? null;
  return ref && ref.type === 'image' ? ref : null;
}

/** Decides which gesture (if any) a pointer-down at the given point starts. */
export function resolveDragSpec(
  ih: InteractionInputHandler,
  container: HTMLElement,
  point: { clientX: number; clientY: number; touch: boolean; shiftKey?: boolean },
  allowInlineFloat: boolean,
): DragSpec | null {
  const ref = selectedSingleImage(ih);
  const coords = ref ? getPointerCoords(container, ih, point.clientX, point.clientY) : null;
  const bbox = ref ? ih.findPictureBbox?.(ref) : null;
  if (!ref || !coords || !bbox) return null;
  const props = safeGetProps(ih, ref);
  const angle = Number(props.rotationAngle ?? 0);
  const onPage = coords.pageIndex === bbox.pageIndex;
  const dir = point.touch
    ? (onPage ? getTouchHandleAtPoint(ih, coords, bbox, angle) : null)
    : (ih.pictureObjectRenderer?.getHandleAtPoint?.(coords.cx, coords.cy) ?? null);
  const base = { ref, bbox, props, startX: point.clientX, startY: point.clientY };
  if (dir) {
    return RESIZE_DIRS.has(dir) && !props.sizeProtect ? { ...base, kind: 'resize', dir } : null;
  }
  if (point.shiftKey || !onPage || !isPointInsideBbox(coords.px, coords.py, bbox, angle)) return null;
  const movable = !props.treatAsChar || (allowInlineFloat && isTopLevelBodyRef(ref));
  return movable ? { ...base, kind: 'move', dir: '' } : null;
}

export function mountObjectInteractionController(
  container: HTMLElement,
  ih: InteractionInputHandler,
  eventBus: InteractionEventBus,
  options: ObjectInteractionOptions = {},
): () => void {
  const doc = (container.ownerDocument || document) as Document;
  const allowInlineFloat = options.allowInlineFloat ?? detectDesktopPlatform() === 'android';
  let active: DragSession | null = null;
  let lastPointer = { clientX: -1, clientY: -1 };

  const syncHoverCursor = (clientX = lastPointer.clientX, clientY = lastPointer.clientY) => {
    if (active || clientX < 0 || clientY < 0) return;
    container.style.cursor = resolveObjectHoverCursor(ih, container, clientX, clientY, allowInlineFloat);
  };

  const startSession = (spec: DragSpec): DragSession => {
    active = createImageDragSession({
      ih,
      allowInlineFloat,
      emitChanged: () => eventBus.emit('document-changed'),
    }, spec);
    return active;
  };

  const endSession = () => {
    active = null;
    unlockDragCursor(doc);
  };

  const startMouseDrag = (spec: DragSpec) => {
    const session = startSession(spec);
    lockDragCursor(container, doc, session.cursor);
    const detach = () => {
      doc.removeEventListener('mousemove', onMove, true);
      doc.removeEventListener('mouseup', onUp, true);
      doc.removeEventListener('keydown', onKey, true);
    };
    const onMove = (ev: MouseEvent) => {
      // Upstream hover logic listens on the container; it must not see drag moves.
      ev.stopPropagation();
      lastPointer = { clientX: ev.clientX, clientY: ev.clientY };
      container.style.cursor = session.cursor;
      session.update(ev.clientX, ev.clientY);
    };
    const onUp = (ev: MouseEvent) => {
      detach();
      endSession();
      session.finish(ev.clientX, ev.clientY);
      syncHoverCursor(ev.clientX, ev.clientY);
    };
    const onKey = (ev: KeyboardEvent) => {
      if (ev.key !== 'Escape') return;
      ev.preventDefault();
      ev.stopPropagation();
      detach();
      endSession();
      session.cancel();
      syncHoverCursor();
    };
    doc.addEventListener('mousemove', onMove, true);
    doc.addEventListener('mouseup', onUp, true);
    doc.addEventListener('keydown', onKey, true);
  };

  const onMouseDownCapture = (e: MouseEvent) => {
    if (e.button !== 0 || active) return;
    lastPointer = { clientX: e.clientX, clientY: e.clientY };
    const spec = resolveDragSpec(ih, container, { ...lastPointer, touch: false, shiftKey: e.shiftKey }, allowInlineFloat);
    if (spec) {
      e.preventDefault();
      e.stopImmediatePropagation();
      startMouseDrag(spec);
      return;
    }
    const hoverCursor = resolveObjectHoverCursor(ih, container, e.clientX, e.clientY, allowInlineFloat);
    if (!hoverCursor) return;
    // Upstream owns this drag (shape, multi-select, rotation); resync once it lets go.
    container.style.cursor = hoverCursor;
    doc.addEventListener('mouseup', (ev) => {
      lastPointer = { clientX: ev.clientX, clientY: ev.clientY };
      queueMicrotask(() => syncHoverCursor(ev.clientX, ev.clientY));
      if (typeof requestAnimationFrame === 'function') requestAnimationFrame(() => syncHoverCursor());
    }, { once: true });
  };

  const onContainerMouseMove = (e: MouseEvent) => {
    lastPointer = { clientX: e.clientX, clientY: e.clientY };
    syncHoverCursor(e.clientX, e.clientY);
  };

  const unmountTouch = mountTouchGestures(container, {
    resolveSpec: (clientX, clientY) => resolveDragSpec(ih, container, { clientX, clientY, touch: true }, allowInlineFloat),
    startSession,
    endSession,
    isBusy: () => active !== null,
  });
  container.addEventListener('mousedown', onMouseDownCapture, true);
  container.addEventListener('mousemove', onContainerMouseMove);

  const unsubs = [
    eventBus.on?.('picture-object-selection-changed', () => syncHoverCursor()),
    eventBus.on?.('table-object-selection-changed', () => syncHoverCursor()),
    eventBus.on?.('document-changed', () => syncHoverCursor()),
  ];

  return () => {
    active?.cancel();
    endSession();
    unmountTouch();
    container.removeEventListener('mousedown', onMouseDownCapture, true);
    container.removeEventListener('mousemove', onContainerMouseMove);
    for (const unsub of unsubs) unsub?.();
  };
}
