/**
 * Pixel budget of a canvas picture that goes into a document (PURE).
 *
 * The picture is shown at most text-width wide, but it is stored at `TARGET_SCALE` x the logical size so it stays
 * sharp when printed. A hard cap keeps the document (and the PNG encode on a phone) small for oversized custom canvases.
 */
import { computeRasterSize, type RasterLimits } from '../ui/raster-math';

export const TARGET_SCALE = 3;
export const DOC_RASTER_LIMITS: RasterLimits = { maxSide: 3600, maxPixels: 6_000_000 };

/** Largest scale <= TARGET_SCALE whose pixel size respects the document budget. */
export function choosePngScale(size: { w: number; h: number }, limits: RasterLimits = DOC_RASTER_LIMITS): number {
  if (!(size.w > 0) || !(size.h > 0)) return 1;
  return computeRasterSize(size.w, size.h, TARGET_SCALE, limits).scale;
}
