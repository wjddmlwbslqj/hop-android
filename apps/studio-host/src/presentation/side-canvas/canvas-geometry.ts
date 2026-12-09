/**
 * Geometry helpers of the document side canvas (PURE): rotated bounds, "keep it reachable" clamping and the uniform
 * fit used when the canvas ratio changes. Elements are plain slide-model elements; rotation is about their center.
 */
import type { SlideElement } from '../model/slide-model';
import { rotatedBounds, type Bounds } from '../ui/raster-math';
import type { CanvasSize } from './canvas-presets';

/** Edge kept clear of the canvas border when content has to be shrunk to fit. */
export const FIT_MARGIN = 6;
/** A part of at least this size (px) of every element always stays inside the canvas so it can still be grabbed. */
export const MIN_VISIBLE = 24;
const MIN_ELEMENT_W = 8;
const MIN_ELEMENT_H = 8;
const MIN_FONT_SIZE = 6;

function finite(value: number, fallback: number): number {
  return Number.isFinite(value) ? value : fallback;
}

/** Axis-aligned bounds of the element as drawn (rotation applied). */
export function elementBounds(el: Pick<SlideElement, 'x' | 'y' | 'w' | 'h' | 'rotation'>): Bounds {
  return rotatedBounds(
    { x: finite(el.x, 0), y: finite(el.y, 0), w: Math.max(0, finite(el.w, 0)), h: Math.max(0, finite(el.h, 0)) },
    finite(el.rotation, 0),
  );
}

export function unionBounds(boxes: readonly Bounds[]): Bounds | null {
  if (boxes.length === 0) return null;
  let left = Infinity;
  let top = Infinity;
  let right = -Infinity;
  let bottom = -Infinity;
  for (const b of boxes) {
    left = Math.min(left, b.x);
    top = Math.min(top, b.y);
    right = Math.max(right, b.x + b.w);
    bottom = Math.max(bottom, b.y + b.h);
  }
  return { x: left, y: top, w: right - left, h: bottom - top };
}

function overshoot(start: number, length: number, limit: number, keep: number): number {
  if (start + length < keep) return keep - (start + length);
  if (start > limit - keep) return limit - keep - start;
  return 0;
}

/**
 * Moves the element so that at least `MIN_VISIBLE` px of it (or all of it when smaller) lies inside the canvas.
 * Returns true when the element moved.
 */
export function keepReachable(el: SlideElement, size: CanvasSize): boolean {
  const box = elementBounds(el);
  const keepX = Math.min(MIN_VISIBLE, box.w || MIN_VISIBLE);
  const keepY = Math.min(MIN_VISIBLE, box.h || MIN_VISIBLE);
  const dx = Math.round(overshoot(box.x, box.w, size.w, keepX));
  const dy = Math.round(overshoot(box.y, box.h, size.h, keepY));
  if (dx === 0 && dy === 0) return false;
  el.x = Math.round(el.x + dx);
  el.y = Math.round(el.y + dy);
  return true;
}

/** Applies `keepReachable` to every element; returns the number of elements that moved. */
export function keepAllReachable(elements: SlideElement[], size: CanvasSize): number {
  return elements.reduce((count, el) => count + (keepReachable(el, size) ? 1 : 0), 0);
}

function scaleTextSizes(el: SlideElement, factor: number): void {
  if (el.kind !== 'text' && el.kind !== 'shape') return;
  for (const paragraph of el.paragraphs) {
    for (const run of paragraph.runs) {
      if (typeof run.fontSize === 'number') run.fontSize = Math.max(MIN_FONT_SIZE, Math.round(run.fontSize * factor * 2) / 2);
    }
  }
  if (el.strokeWidth !== undefined && el.strokeWidth > 0) el.strokeWidth = Math.max(0.5, Math.round(el.strokeWidth * factor * 10) / 10);
}

/** Scales one element about (originX, originY); position follows the element center so rotation stays correct. */
function scaleElement(el: SlideElement, originX: number, originY: number, factor: number): void {
  const cx = originX + (el.x + el.w / 2 - originX) * factor;
  const cy = originY + (el.y + el.h / 2 - originY) * factor;
  el.w = Math.max(MIN_ELEMENT_W, Math.round(el.w * factor));
  el.h = Math.max(MIN_ELEMENT_H, Math.round(el.h * factor));
  el.x = Math.round(cx - el.w / 2);
  el.y = Math.round(cy - el.h / 2);
  scaleTextSizes(el, factor);
}

function translateAll(elements: SlideElement[], dx: number, dy: number): void {
  for (const el of elements) {
    el.x = Math.round(el.x + dx);
    el.y = Math.round(el.y + dy);
  }
}

export function isInside(box: Bounds, size: CanvasSize): boolean {
  return box.x >= -0.5 && box.y >= -0.5 && box.x + box.w <= size.w + 0.5 && box.y + box.h <= size.h + 0.5;
}

/**
 * Ratio switch: content that already lies inside the new canvas is left alone; otherwise ALL elements are scaled
 * uniformly (positions, sizes, font sizes) just enough to fit and shifted inside, so nothing is cut off and the
 * composition keeps its proportions. Returns true when anything changed.
 */
export function fitElementsIntoCanvas(elements: SlideElement[], size: CanvasSize): boolean {
  const box = unionBounds(elements.map(elementBounds));
  if (!box || box.w <= 0 || box.h <= 0 || isInside(box, size)) return false;
  const factor = Math.min(1, (size.w - FIT_MARGIN * 2) / box.w, (size.h - FIT_MARGIN * 2) / box.h);
  if (factor < 1) for (const el of elements) scaleElement(el, box.x, box.y, factor);
  const next = unionBounds(elements.map(elementBounds));
  if (!next) return true;
  const dx = overshootInto(next.x, next.w, size.w);
  const dy = overshootInto(next.y, next.h, size.h);
  if (dx !== 0 || dy !== 0) translateAll(elements, dx, dy);
  return true;
}

/** Shift that brings [start, start + length] inside [FIT_MARGIN, limit - FIT_MARGIN] (centered when it cannot fit). */
function overshootInto(start: number, length: number, limit: number): number {
  const lo = FIT_MARGIN;
  const hi = limit - FIT_MARGIN;
  if (length >= hi - lo) return Math.round((limit - length) / 2 - start);
  if (start < lo) return Math.round(lo - start);
  if (start + length > hi) return Math.round(hi - (start + length));
  return 0;
}
