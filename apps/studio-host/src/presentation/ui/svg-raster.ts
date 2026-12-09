/**
 * Browser-only helpers that turn SVG markup into PNG bytes: data-URL <img> decode + canvas. No foreignObject,
 * no Blob URLs, no external references (the canvas never gets tainted). Pure size math lives in raster-math.ts.
 */
import { SVG_FONT_STACK, SVG_NS } from '../../charts/svg-util';
import {
  computeRasterSize,
  DEFAULT_RASTER_LIMITS,
  RasterError,
  type RasterLimits,
  type RasterSize,
} from './raster-math';

export { computeRasterSize, DEFAULT_RASTER_LIMITS, RasterError };
export type { RasterErrorCode, RasterLimits, RasterSize } from './raster-math';

export interface RasterizeOptions {
  /** Logical size of the SVG (its viewBox is used when the root has none). */
  width: number;
  height: number;
  scale?: number;
  /** Fill behind the SVG; null/undefined = transparent. */
  background?: string | null;
  limits?: RasterLimits;
  timeoutMs?: number;
}

const DEFAULT_TIMEOUT_MS = 8000;

/** Parses the markup with a strict XML parser, rejects unsafe content and pins numeric size + font stack. */
export function prepareSvgForImage(markup: string, pxW: number, pxH: number, logicalW: number, logicalH: number): string {
  if (typeof markup !== 'string' || !markup.trim()) throw new RasterError('invalid-svg', 'Empty SVG markup');
  const doc = new DOMParser().parseFromString(markup, 'image/svg+xml');
  const root = doc.documentElement;
  if (!root || root.localName !== 'svg' || doc.getElementsByTagName('parsererror').length > 0) {
    throw new RasterError('invalid-svg', 'SVG markup is not well-formed');
  }
  if (doc.getElementsByTagNameNS('*', 'foreignObject').length > 0 || doc.getElementsByTagNameNS('*', 'script').length > 0) {
    throw new RasterError('unsafe-svg', 'SVG contains foreignObject or script');
  }
  if (!root.getAttribute('xmlns')) root.setAttribute('xmlns', SVG_NS);
  if (!root.getAttribute('viewBox')) root.setAttribute('viewBox', `0 0 ${logicalW} ${logicalH}`);
  root.setAttribute('width', String(pxW));
  root.setAttribute('height', String(pxH));
  if (!root.getAttribute('font-family')) root.setAttribute('font-family', SVG_FONT_STACK);
  return new XMLSerializer().serializeToString(root);
}

export async function loadSvgImage(svgMarkup: string, timeoutMs = DEFAULT_TIMEOUT_MS): Promise<HTMLImageElement> {
  const img = new Image();
  const url = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svgMarkup)}`;
  let timer: ReturnType<typeof setTimeout> | undefined;
  try {
    await Promise.race([
      new Promise<void>((resolve, reject) => {
        img.onload = () => resolve();
        img.onerror = () => reject(new RasterError('decode-failed', 'SVG image failed to decode'));
        img.src = url;
      }),
      new Promise<never>((_resolve, reject) => {
        timer = setTimeout(() => reject(new RasterError('decode-timeout', `SVG image did not decode within ${timeoutMs} ms`)), timeoutMs);
      }),
    ]);
  } finally {
    if (timer !== undefined) clearTimeout(timer);
  }
  try {
    await img.decode();
  } catch {
    // onload already fired; decode() can reject for SVG on some engines and is only an optimization.
  }
  return img;
}

export function createRasterCanvas(pxW: number, pxH: number): { canvas: HTMLCanvasElement; ctx: CanvasRenderingContext2D } {
  const canvas = document.createElement('canvas');
  canvas.width = pxW;
  canvas.height = pxH;
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new RasterError('canvas-unavailable', 'Canvas 2D context unavailable');
  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = 'high';
  return { canvas, ctx };
}

export function dataUrlToBytes(dataUrl: string): Uint8Array {
  const bin = atob(dataUrl.slice(dataUrl.indexOf(',') + 1));
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i += 1) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

export function bytesToDataUrl(bytes: Uint8Array, mime = 'image/png'): string {
  let bin = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) bin += String.fromCharCode(...bytes.subarray(i, i + chunk));
  return `data:${mime};base64,${btoa(bin)}`;
}

export async function canvasToPngBytes(canvas: HTMLCanvasElement): Promise<Uint8Array> {
  const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, 'image/png'));
  if (blob && blob.size > 0) return new Uint8Array(await blob.arrayBuffer());
  try {
    const bytes = dataUrlToBytes(canvas.toDataURL('image/png'));
    if (bytes.length > 0) return bytes;
  } catch (error) {
    throw new RasterError('encode-failed', 'PNG encoding failed', error);
  }
  throw new RasterError('encode-failed', 'PNG encoding produced no data');
}

