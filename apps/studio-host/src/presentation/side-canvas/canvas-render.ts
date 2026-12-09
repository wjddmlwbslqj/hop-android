/**
 * Renders the side canvas to the PNG that goes into the document (DOM: uses the shared slide rasterizer, so what the
 * canvas shows is what the picture contains).
 */
import { renderSlideElementsToPngBytes } from '../ui/slide-shapes-svg';
import { CANVAS_WHITE } from './canvas-deck';
import { choosePngScale } from './canvas-raster';
import type { CanvasSession } from './canvas-session';

export interface RenderedCanvas {
  bytes: Uint8Array;
  /** logical size: the document places the picture at 75 HU per unit, scaled down to the text width */
  logicalWidth: number;
  logicalHeight: number;
  pixelWidth: number;
  pixelHeight: number;
}

export async function renderCanvasPng(session: CanvasSession): Promise<RenderedCanvas> {
  const size = session.size;
  const result = await renderSlideElementsToPngBytes(session.elements, {
    width: size.w,
    height: size.h,
    scale: choosePngScale(size),
    background: session.background === 'transparent' ? null : CANVAS_WHITE,
  });
  return { bytes: result.bytes, logicalWidth: size.w, logicalHeight: size.h, pixelWidth: result.pixelWidth, pixelHeight: result.pixelHeight };
}
