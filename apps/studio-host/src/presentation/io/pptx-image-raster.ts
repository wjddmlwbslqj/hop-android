/**
 * Browser rasterizer for images a PPTX can not hold (SVG, AVIF, ICO, ...): decode with `<img>`, draw on a canvas, keep
 * the PNG. DOM glue only (covered by the browser e2e run); returns null wherever there is no canvas (Node, tests).
 */
import type { ImageRasterizer } from './pptx-media';

const DECODE_TIMEOUT_MS = 8000;
const MAX_SIDE_PX = 2400;

function loadImage(url: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    const timer = window.setTimeout(() => reject(new Error('image decode timeout')), DECODE_TIMEOUT_MS);
    img.onload = () => {
      window.clearTimeout(timer);
      resolve(img);
    };
    img.onerror = () => {
      window.clearTimeout(timer);
      reject(new Error('image decode failed'));
    };
    img.src = url;
  });
}

function canvasToPng(canvas: HTMLCanvasElement): Promise<Uint8Array | null> {
  return new Promise((resolve) => {
    canvas.toBlob((blob) => {
      if (!blob) {
        resolve(null);
        return;
      }
      void blob.arrayBuffer().then((buffer) => resolve(new Uint8Array(buffer)), () => resolve(null));
    }, 'image/png');
  });
}

export const browserImageRasterizer: ImageRasterizer = async (source, widthPx, heightPx) => {
  if (typeof document === 'undefined' || typeof Image === 'undefined' || typeof URL.createObjectURL !== 'function') return null;
  const copy = new Uint8Array(source.bytes.byteLength);
  copy.set(source.bytes);
  const url = URL.createObjectURL(new Blob([copy], { type: source.mime || 'application/octet-stream' }));
  try {
    const img = await loadImage(url);
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.min(MAX_SIDE_PX, Math.round(widthPx)));
    canvas.height = Math.max(1, Math.min(MAX_SIDE_PX, Math.round(heightPx)));
    const ctx = canvas.getContext('2d');
    if (!ctx) return null;
    ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
    return await canvasToPng(canvas);
  } catch {
    return null;
  } finally {
    URL.revokeObjectURL(url);
  }
};
