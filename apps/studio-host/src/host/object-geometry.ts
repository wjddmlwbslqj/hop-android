/**
 * Pure geometry for HOP-owned picture move/resize gestures.
 *
 * Page coordinates are CSS px at zoom 1 (1 px = 75 HWPUNIT). Offsets are HWPUNIT values relative
 * to the picture's alignment anchor, so every px delta goes through `offsetDeltaHwp`.
 */

export const PX_TO_HWP = 75;
export const MIN_BOX_PX = 8;
export const MIN_BOX_HWP = 375;

export interface BoxPx {
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface PageSizePx {
  width: number;
  height: number;
}

export interface SafeResizeParams {
  dir: string;
  bbox: BoxPx;
  startClientX: number;
  startClientY: number;
  clientX: number;
  clientY: number;
  zoom: number;
  rotationAngle?: number;
  treatAsChar?: boolean;
  horzAlign?: string;
  vertAlign?: string;
  origWidthHwp: number;
  origHeightHwp: number;
  origHorzOffset: number;
  origVertOffset: number;
  /** When given (and the picture is not rotated), the moving edges stay on the paper. */
  page?: PageSizePx;
}

export interface SafeResizeResult {
  bbox: { x: number; y: number; width: number; height: number };
  widthHwp: number;
  heightHwp: number;
  horzOffset: number;
  vertOffset: number;
}

type AxisAnchor = 'start' | 'center' | 'end';

/**
 * Which edge of the reference area the offset is measured from.
 * Inside behaves like Left/Top and Outside like Right/Bottom (odd-page layout).
 */
export function classifyAlign(align?: string): AxisAnchor {
  const value = typeof align === 'string' ? align.trim().toLowerCase() : '';
  if (value === 'center') return 'center';
  if (value === 'right' || value === 'bottom' || value === 'outside') return 'end';
  return 'start';
}

/**
 * Offset change for a box whose near edge moved by `dPosPx` and whose size changed by `dSizePx`.
 *
 * The engine places the box at `ref + off` (start), `ref + (refSize - size) / 2 + off` (center)
 * or `ref + refSize - size - off` (end), so solving for `off` gives the three cases below.
 */
export function offsetDeltaHwp(align: string | undefined, dPosPx: number, dSizePx = 0): number {
  const anchor = classifyAlign(align);
  if (anchor === 'center') return Math.round((dPosPx + dSizePx / 2) * PX_TO_HWP);
  if (anchor === 'end') return Math.round(-(dPosPx + dSizePx) * PX_TO_HWP);
  return Math.round(dPosPx * PX_TO_HWP);
}

export function resolveRotatedResizeCursor(dir: string, angleDeg: number): string {
  if (dir === 'rotate') return 'grab';
  const dirs = ['n', 'ne', 'e', 'se', 's', 'sw', 'w', 'nw'];
  const idx = dirs.indexOf(dir);
  if (idx === -1) return '';
  const normalized = ((angleDeg % 360) + 360) % 360;
  const rotated = dirs[(idx + Math.round(normalized / 45)) % 8];
  if (rotated === 'n' || rotated === 's') return 'ns-resize';
  if (rotated === 'e' || rotated === 'w') return 'ew-resize';
  return rotated === 'nw' || rotated === 'se' ? 'nwse-resize' : 'nesw-resize';
}

export function isPointInsideBbox(px: number, py: number, bbox: BoxPx, angleDeg = 0): boolean {
  if (angleDeg === 0) {
    return px >= bbox.x && px <= bbox.x + bbox.w && py >= bbox.y && py <= bbox.y + bbox.h;
  }
  const rad = (-angleDeg * Math.PI) / 180;
  const dx = px - (bbox.x + bbox.w / 2);
  const dy = py - (bbox.y + bbox.h / 2);
  const lx = dx * Math.cos(rad) - dy * Math.sin(rad);
  const ly = dx * Math.sin(rad) + dy * Math.cos(rad);
  return Math.abs(lx) <= bbox.w / 2 && Math.abs(ly) <= bbox.h / 2;
}

/** Keeps `pos..pos+size` on `0..limit`; a box that already sticks out may stay where it is. */
function clampAxis(pos0: number, size: number, limit: number, next: number): number {
  const lo = Math.min(0, limit - size, pos0);
  const hi = Math.max(0, limit - size, pos0);
  return Math.min(hi, Math.max(lo, next));
}

/** Clamps a move delta (px) so the picture cannot be dragged off the paper. */
export function clampMoveDelta(bbox: BoxPx, dx: number, dy: number, page?: PageSizePx): { dx: number; dy: number } {
  if (!page || !(page.width > 0) || !(page.height > 0)) return { dx, dy };
  return {
    dx: clampAxis(bbox.x, bbox.w, page.width, bbox.x + dx) - bbox.x,
    dy: clampAxis(bbox.y, bbox.h, page.height, bbox.y + dy) - bbox.y,
  };
}

/** Move offsets (HWPUNIT) for a picture dragged by a client-space delta. */
export function computePictureMoveOffsets(params: {
  bbox: BoxPx;
  deltaClientX: number;
  deltaClientY: number;
  zoom: number;
  horzAlign?: string;
  vertAlign?: string;
  origHorzOffset: number;
  origVertOffset: number;
  page?: PageSizePx;
}): { horzOffset: number; vertOffset: number; dx: number; dy: number } {
  const zoom = params.zoom > 0 ? params.zoom : 1;
  const { dx, dy } = clampMoveDelta(params.bbox, params.deltaClientX / zoom, params.deltaClientY / zoom, params.page);
  return {
    dx,
    dy,
    horzOffset: params.origHorzOffset + offsetDeltaHwp(params.horzAlign, dx),
    vertOffset: params.origVertOffset + offsetDeltaHwp(params.vertAlign, dy),
  };
}

interface ResizedFrame {
  w: number;
  h: number;
}

function resizedFrame(params: SafeResizeParams, w0: number, h0: number, cosA: number, sinA: number): ResizedFrame {
  const zoom = params.zoom > 0 ? params.zoom : 1;
  const dx = (params.clientX - params.startClientX) / zoom;
  const dy = (params.clientY - params.startClientY) / zoom;
  const localDx = dx * cosA + dy * sinA;
  const localDy = -dx * sinA + dy * cosA;
  let w = w0;
  let h = h0;
  if (params.dir.includes('e')) w = w0 + localDx;
  if (params.dir.includes('w')) w = w0 - localDx;
  if (params.dir.includes('s')) h = h0 + localDy;
  if (params.dir.includes('n')) h = h0 - localDy;
  return { w: Math.max(w, MIN_BOX_PX), h: Math.max(h, MIN_BOX_PX) };
}

/** Limits the moving edges of an unrotated box to the paper. */
function clampFrameToPage(params: SafeResizeParams, frame: ResizedFrame, w0: number, h0: number): ResizedFrame {
  const page = params.page;
  if (!page || !(page.width > 0) || !(page.height > 0)) return frame;
  const { x, y } = params.bbox;
  let { w, h } = frame;
  if (params.dir.includes('w')) w = Math.min(w, Math.max(w0, x + w0));
  if (params.dir.includes('e')) w = Math.min(w, Math.max(w0, page.width - x));
  if (params.dir.includes('n')) h = Math.min(h, Math.max(h0, y + h0));
  if (params.dir.includes('s')) h = Math.min(h, Math.max(h0, page.height - y));
  return { w: Math.max(w, MIN_BOX_PX), h: Math.max(h, MIN_BOX_PX) };
}

/** Top-left of the resized box so that the handle opposite to `dir` stays put (rotation aware). */
function pivotedOrigin(params: SafeResizeParams, frame: ResizedFrame, w0: number, h0: number, cosA: number, sinA: number) {
  const { dir, bbox } = params;
  const sx = dir.includes('e') ? -1 : dir.includes('w') ? 1 : 0;
  const sy = dir.includes('s') ? -1 : dir.includes('n') ? 1 : 0;
  const pivotX = bbox.x + w0 / 2 + (sx * w0 / 2) * cosA - (sy * h0 / 2) * sinA;
  const pivotY = bbox.y + h0 / 2 + (sx * w0 / 2) * sinA + (sy * h0 / 2) * cosA;
  const cx = pivotX - ((sx * frame.w / 2) * cosA - (sy * frame.h / 2) * sinA);
  const cy = pivotY - ((sx * frame.w / 2) * sinA + (sy * frame.h / 2) * cosA);
  return { x: cx - frame.w / 2, y: cy - frame.h / 2 };
}

export function computeSafePictureResize(params: SafeResizeParams): SafeResizeResult {
  const angleDeg = params.rotationAngle ?? 0;
  const rad = (angleDeg * Math.PI) / 180;
  const cosA = Math.cos(rad);
  const sinA = Math.sin(rad);
  const w0 = Math.max(params.bbox.w, MIN_BOX_PX);
  const h0 = Math.max(params.bbox.h, MIN_BOX_PX);
  let frame = resizedFrame(params, w0, h0, cosA, sinA);
  if (angleDeg === 0) frame = clampFrameToPage(params, frame, w0, h0);

  const keepWidth = angleDeg === 0 && (params.dir === 'n' || params.dir === 's');
  const keepHeight = angleDeg === 0 && (params.dir === 'e' || params.dir === 'w');
  const widthHwp = keepWidth ? params.origWidthHwp : Math.max(Math.round(frame.w * PX_TO_HWP), MIN_BOX_HWP);
  const heightHwp = keepHeight ? params.origHeightHwp : Math.max(Math.round(frame.h * PX_TO_HWP), MIN_BOX_HWP);

  if (params.treatAsChar) {
    // Inline pictures keep their line position: the engine grows them right/down.
    return {
      bbox: { x: params.bbox.x, y: params.bbox.y, width: frame.w, height: frame.h },
      widthHwp,
      heightHwp,
      horzOffset: params.origHorzOffset,
      vertOffset: params.origVertOffset,
    };
  }

  const origin = pivotedOrigin(params, frame, w0, h0, cosA, sinA);
  const dWidthPx = (widthHwp - params.origWidthHwp) / PX_TO_HWP;
  const dHeightPx = (heightHwp - params.origHeightHwp) / PX_TO_HWP;
  return {
    bbox: { x: origin.x, y: origin.y, width: frame.w, height: frame.h },
    widthHwp,
    heightHwp,
    horzOffset: params.origHorzOffset + offsetDeltaHwp(params.horzAlign, origin.x - params.bbox.x, dWidthPx),
    vertOffset: params.origVertOffset + offsetDeltaHwp(params.vertAlign, origin.y - params.bbox.y, dHeightPx),
  };
}
