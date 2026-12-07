/**
 * Pointer hit-testing and cursor helpers for picture/table object selections.
 */
import { isPointInsideBbox, resolveRotatedResizeCursor } from './object-geometry';
import {
  safeGetProps,
  type InteractionInputHandler,
  type PictureBboxLike,
} from './object-interaction-types';

const TOUCH_HANDLE_RADIUS_PX = 22;
const MIN_TOUCH_HANDLE_RADIUS_PX = 10;
const DRAG_CURSOR_CLASS = 'hop-object-dragging';
const DRAG_CURSOR_VAR = '--hop-object-drag-cursor';

export interface PointerCoords {
  cx: number;
  cy: number;
  zoom: number;
  sc: HTMLElement;
  pageIndex: number;
  px: number;
  py: number;
}

export function getPointerCoords(
  container: HTMLElement,
  ih: InteractionInputHandler,
  clientX: number,
  clientY: number,
): PointerCoords | null {
  const sc = container.querySelector('#scroll-content') as HTMLElement | null;
  if (!sc) return null;
  const rect = sc.getBoundingClientRect();
  const cx = clientX - rect.left;
  const cy = clientY - rect.top;
  const zoom = ih.viewportManager?.getZoom?.() ?? 1;
  const pageIndex = ih.virtualScroll?.getPageAtPoint?.(cx, cy) ?? 0;
  const pageLeft = ih.virtualScroll?.getPageLeftResolved?.(pageIndex, sc.clientWidth) ?? 0;
  const pageOffset = ih.virtualScroll?.getPageOffset?.(pageIndex) ?? 0;
  return {
    cx, cy, zoom, sc, pageIndex,
    px: (cx - pageLeft) / (zoom || 1),
    py: (cy - pageOffset) / (zoom || 1),
  };
}

function resolvePictureHandleCursor(ih: InteractionInputHandler, dir: string): string {
  if (ih.cursor?.isMultiPictureSelection?.() === true) {
    const refs = ih.cursor?.getSelectedPictureRefs?.() ?? [];
    return refs.some((r) => safeGetProps(ih, r).sizeProtect) ? '' : resolveRotatedResizeCursor(dir, 0);
  }
  const ref = ih.cursor?.getSelectedPictureRef?.() ?? null;
  if (!ref || ref.type === 'equation') return '';
  const props = safeGetProps(ih, ref);
  if (props.sizeProtect) return '';
  if (ref.type === 'line' && (dir === 'sw' || dir === 'ne')) return 'crosshair';
  return resolveRotatedResizeCursor(dir, Number(props.rotationAngle ?? 0));
}

function resolvePictureBodyCursor(ih: InteractionInputHandler, coords: PointerCoords, inlineMovable: boolean): string {
  const isMulti = ih.cursor?.isMultiPictureSelection?.() === true;
  if (isMulti) {
    const refs = ih.cursor?.getSelectedPictureRefs?.() ?? [];
    const boxes = refs.map((r) => ih.findPictureBbox?.(r)).filter((b): b is PictureBboxLike => Boolean(b));
    const hit = boxes.some((b) => coords.pageIndex === b.pageIndex && isPointInsideBbox(coords.px, coords.py, b));
    return hit && refs.some((r) => !safeGetProps(ih, r).treatAsChar) ? 'move' : '';
  }
  const ref = ih.cursor?.getSelectedPictureRef?.() ?? null;
  if (!ref || ref.type === 'equation') return '';
  const bbox = ih.findPictureBbox?.(ref);
  const props = safeGetProps(ih, ref);
  if (!bbox || coords.pageIndex !== bbox.pageIndex) return '';
  if (!isPointInsideBbox(coords.px, coords.py, bbox, Number(props.rotationAngle ?? 0))) return '';
  return props.treatAsChar && !(inlineMovable && ref.type === 'image') ? '' : 'move';
}

export function resolveObjectHoverCursor(
  ih: InteractionInputHandler,
  container: HTMLElement,
  clientX: number,
  clientY: number,
  inlineMovable = false,
): string {
  const coords = getPointerCoords(container, ih, clientX, clientY);
  if (!coords) return '';
  if (ih.cursor?.isInPictureObjectSelection?.()) {
    const dir = ih.pictureObjectRenderer?.getHandleAtPoint?.(coords.cx, coords.cy) ?? null;
    return dir ? resolvePictureHandleCursor(ih, dir) : resolvePictureBodyCursor(ih, coords, inlineMovable);
  }
  if (ih.cursor?.isInTableObjectSelection?.()) {
    const dir = ih.tableObjectRenderer?.getHandleAtPoint?.(coords.cx, coords.cy) ?? null;
    return dir ? resolveRotatedResizeCursor(dir, 0) : '';
  }
  return '';
}

/**
 * Which resize handle a finger at (px, py) grabs on a box centred at (midX, midY), or null for a
 * move. Handles are finger sized, but never so large that they swallow the box: on a small (or
 * zoomed-out) picture a touch closer to the centre than to every handle is a move.
 */
export function pickTouchHandle(
  px: number,
  py: number,
  box: { midX: number; midY: number; w: number; h: number },
  angleDeg: number,
): string | null {
  const { midX, midY, w, h } = box;
  const rad = (angleDeg * Math.PI) / 180;
  const cos = Math.cos(rad);
  const sin = Math.sin(rad);
  const localX = (px - midX) * cos + (py - midY) * sin;
  const localY = -(px - midX) * sin + (py - midY) * cos;
  const inside = Math.abs(localX) <= w / 2 && Math.abs(localY) <= h / 2;
  const toCentre = Math.hypot(localX, localY);
  const radius = Math.min(TOUCH_HANDLE_RADIUS_PX, Math.max(MIN_TOUCH_HANDLE_RADIUS_PX, Math.min(w, h) / 3));
  const points: Array<[string, number, number]> = [
    ['nw', -w / 2, -h / 2], ['n', 0, -h / 2], ['ne', w / 2, -h / 2], ['e', w / 2, 0],
    ['se', w / 2, h / 2], ['s', 0, h / 2], ['sw', -w / 2, h / 2], ['w', -w / 2, 0],
  ];
  let bestDir: string | null = null;
  let bestDist = radius;
  for (const [dir, hx, hy] of points) {
    const dist = Math.hypot(localX - hx, localY - hy);
    if (dist <= bestDist && !(inside && toCentre < dist)) {
      bestDist = dist;
      bestDir = dir;
    }
  }
  return bestDir;
}

/** Finger-sized handle hit test (rotation aware) in scroll-content coordinates. */
export function getTouchHandleAtPoint(
  ih: InteractionInputHandler,
  coords: PointerCoords,
  bbox: PictureBboxLike,
  angleDeg: number,
): string | null {
  const zoom = coords.zoom;
  const pl = ih.virtualScroll?.getPageLeftResolved?.(bbox.pageIndex, coords.sc.clientWidth) ?? 0;
  const po = ih.virtualScroll?.getPageOffset?.(bbox.pageIndex) ?? 0;
  const w = bbox.w * zoom;
  const h = bbox.h * zoom;
  const midX = pl + bbox.x * zoom + w / 2;
  const midY = po + bbox.y * zoom + h / 2;
  return pickTouchHandle(coords.cx, coords.cy, { midX, midY, w, h }, angleDeg);
}

/**
 * Pins one cursor on the whole page while a HOP drag runs, so hover logic (upstream or child
 * elements with their own cursor) cannot swap it for another function's cursor mid-gesture.
 */
export function lockDragCursor(container: HTMLElement, doc: Document, cursor: string): void {
  container.style.cursor = cursor;
  const root = doc.documentElement as HTMLElement | undefined;
  if (!root?.classList || !root.style) return;
  root.style.setProperty(DRAG_CURSOR_VAR, cursor || 'default');
  root.classList.add(DRAG_CURSOR_CLASS);
}

export function unlockDragCursor(doc: Document): void {
  const root = doc.documentElement as HTMLElement | undefined;
  if (!root?.classList || !root.style) return;
  root.classList.remove(DRAG_CURSOR_CLASS);
  root.style.removeProperty(DRAG_CURSOR_VAR);
}
