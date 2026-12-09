/** PURE math + typed error for the SVG/PNG rasterizers (Node-testable). */

export type RasterErrorCode =
  | 'bad-size'
  | 'invalid-svg'
  | 'unsafe-svg'
  | 'decode-failed'
  | 'decode-timeout'
  | 'canvas-unavailable'
  | 'encode-failed';

export class RasterError extends Error {
  readonly code: RasterErrorCode;

  constructor(code: RasterErrorCode, message: string, cause?: unknown) {
    super(message);
    this.name = 'RasterError';
    this.code = code;
    if (cause !== undefined) (this as { cause?: unknown }).cause = cause;
  }
}

export interface RasterLimits {
  maxSide: number;
  maxPixels: number;
}

/** WebViews (Android/iOS) silently fail above ~16.7 megapixels; 4096 is the portable canvas side limit. */
export const DEFAULT_RASTER_LIMITS: RasterLimits = { maxSide: 4096, maxPixels: 16_777_216 };

export interface RasterSize {
  /** Requested scale after clamping (unrounded). */
  scale: number;
  pxW: number;
  pxH: number;
  /** Exact per-axis factors from logical units to pixels (pxW / wPt, pxH / hPt). */
  scaleX: number;
  scaleY: number;
  clamped: boolean;
}

/**
 * Logical size (pt/CSS px) x scale -> canvas pixels, clamped to `limits`. Never multiplies by devicePixelRatio so
 * exports are deterministic across devices.
 */
export function computeRasterSize(wPt: number, hPt: number, scale = 2, limits: RasterLimits = DEFAULT_RASTER_LIMITS): RasterSize {
  if (!Number.isFinite(wPt) || !Number.isFinite(hPt) || wPt <= 0 || hPt <= 0) {
    throw new RasterError('bad-size', `Invalid raster size ${wPt}x${hPt}`);
  }
  const wanted = Number.isFinite(scale) && scale > 0 ? scale : 1;
  const s = Math.min(wanted, limits.maxSide / Math.max(wPt, hPt), Math.sqrt(limits.maxPixels / (wPt * hPt)));
  let pxW = Math.max(1, Math.round(wPt * s));
  let pxH = Math.max(1, Math.round(hPt * s));
  if (pxW > limits.maxSide || pxH > limits.maxSide || pxW * pxH > limits.maxPixels) {
    pxW = Math.max(1, Math.floor(wPt * s));
    pxH = Math.max(1, Math.floor(hPt * s));
  }
  return { scale: s, pxW, pxH, scaleX: pxW / wPt, scaleY: pxH / hPt, clamped: s < wanted - 1e-9 };
}

export interface GradientLine {
  x0: number;
  y0: number;
  x1: number;
  y1: number;
}

/**
 * Canvas gradient line equivalent to CSS `linear-gradient(<angle>deg, ...)` on a w x h box
 * (0deg = bottom -> top, 90deg = left -> right), which is what the slide DOM renderer uses for backgrounds.
 */
export function cssGradientLine(w: number, h: number, angleDeg: number): GradientLine {
  const a = (angleDeg * Math.PI) / 180;
  const len = Math.abs(w * Math.sin(a)) + Math.abs(h * Math.cos(a));
  const dx = (Math.sin(a) * len) / 2;
  const dy = (-Math.cos(a) * len) / 2;
  const cx = w / 2;
  const cy = h / 2;
  return { x0: cx - dx, y0: cy - dy, x1: cx + dx, y1: cy + dy };
}

export interface Bounds {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** Axis-aligned bounds of a rectangle rotated about its center (CSS `transform: rotate()` default origin). */
export function rotatedBounds(box: Bounds, rotationDeg: number): Bounds {
  if (!rotationDeg) return { ...box };
  const a = (rotationDeg * Math.PI) / 180;
  const cos = Math.abs(Math.cos(a));
  const sin = Math.abs(Math.sin(a));
  const w = box.w * cos + box.h * sin;
  const h = box.w * sin + box.h * cos;
  const cx = box.x + box.w / 2;
  const cy = box.y + box.h / 2;
  return { x: cx - w / 2, y: cy - h / 2, w, h };
}

/** CSS `drop-shadow(0 4px 10px rgba(15,23,42,0.22))` used by the DOM renderer for shape shadows. */
export const SHAPE_SHADOW = { offsetY: 4, blur: 10, color: 'rgba(15,23,42,0.22)' } as const;

export function expandBounds(b: Bounds, margin: number): Bounds {
  return { x: b.x - margin, y: b.y - margin, w: b.w + margin * 2, h: b.h + margin * 2 };
}
