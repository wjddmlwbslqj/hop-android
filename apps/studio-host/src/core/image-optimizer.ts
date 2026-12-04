export interface PreparedImage {
  data: Uint8Array;
  ext: string;
  width: number;
  height: number;
  fileName: string;
  wasOptimized: boolean;
}

export interface ImageOptimizeOptions {
  maxEdgePx?: number;
  maxPassthroughBytes?: number;
  jpegQuality?: number;
}

interface DecodedImageSource {
  width: number;
  height: number;
  draw: (ctx: CanvasDrawContext, width: number, height: number) => void;
  release: () => void;
}

type CanvasDrawContext = CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D;

const DEFAULT_MAX_EDGE_PX = 1920;
const DEFAULT_MAX_PASSTHROUGH_BYTES = 512 * 1024;
const DEFAULT_JPEG_QUALITY = 0.85;

export function computeScaledDimensions(
  width: number,
  height: number,
  maxEdgePx: number,
): { width: number; height: number } {
  if (width <= 0 || height <= 0 || maxEdgePx <= 0) {
    return {
      width: Math.max(1, Math.round(width)),
      height: Math.max(1, Math.round(height)),
    };
  }
  const longestEdge = Math.max(width, height);
  if (longestEdge <= maxEdgePx) {
    return { width: Math.round(width), height: Math.round(height) };
  }
  const scale = maxEdgePx / longestEdge;
  return {
    width: Math.max(1, Math.round(width * scale)),
    height: Math.max(1, Math.round(height * scale)),
  };
}

export async function optimizeImageForDocument(
  file: File,
  options: ImageOptimizeOptions = {},
): Promise<PreparedImage> {
  const maxEdgePx = options.maxEdgePx ?? DEFAULT_MAX_EDGE_PX;
  const maxPassthroughBytes = options.maxPassthroughBytes ?? DEFAULT_MAX_PASSTHROUGH_BYTES;
  const jpegQuality = options.jpegQuality ?? DEFAULT_JPEG_QUALITY;
  const mime = (file.type || '').toLowerCase();
  const sourceExt = resolveExtension(file.name, mime);

  const source = await decodeImageSource(file);
  try {
    if (source.width <= 0 || source.height <= 0) {
      throw new Error('이미지 크기를 확인할 수 없습니다.');
    }

    if (mime === 'image/gif' || sourceExt === 'gif') {
      return {
        data: new Uint8Array(await file.arrayBuffer()),
        ext: 'gif',
        width: source.width,
        height: source.height,
        fileName: replaceFileExtension(file.name, 'gif'),
        wasOptimized: false,
      };
    }

    const target = computeScaledDimensions(source.width, source.height, maxEdgePx);
    const resized = target.width !== source.width || target.height !== source.height;
    const isSmallLossless =
      (mime === 'image/png' || mime === 'image/bmp' || sourceExt === 'png' || sourceExt === 'bmp')
      && !resized
      && file.size <= maxPassthroughBytes;

    if (isSmallLossless) {
      const ext = sourceExt === 'bmp' ? 'bmp' : 'png';
      return {
        data: new Uint8Array(await file.arrayBuffer()),
        ext,
        width: source.width,
        height: source.height,
        fileName: replaceFileExtension(file.name, ext),
        wasOptimized: false,
      };
    }

    const sourceIsPng = mime === 'image/png' || sourceExt === 'png';
    const encoded = await encodeCanvasImage(
      source,
      target.width,
      target.height,
      sourceIsPng,
      jpegQuality,
    );
    const outputExt = encoded.mime === 'image/png' ? 'png' : 'jpg';

    if (!resized && sourceIsPng && encoded.bytes.byteLength >= file.size) {
      return {
        data: new Uint8Array(await file.arrayBuffer()),
        ext: 'png',
        width: source.width,
        height: source.height,
        fileName: replaceFileExtension(file.name, 'png'),
        wasOptimized: false,
      };
    }

    return {
      data: encoded.bytes,
      ext: outputExt,
      width: target.width,
      height: target.height,
      fileName: replaceFileExtension(file.name, outputExt),
      wasOptimized: true,
    };
  } finally {
    source.release();
  }
}

async function decodeImageSource(file: File): Promise<DecodedImageSource> {
  if (typeof createImageBitmap === 'function') {
    try {
      const bitmap = await createImageBitmap(file, { imageOrientation: 'from-image' });
      return {
        width: bitmap.width,
        height: bitmap.height,
        draw: (ctx, width, height) => {
          ctx.drawImage(bitmap, 0, 0, width, height);
        },
        release: () => {
          bitmap.close();
        },
      };
    } catch {
      // Fallback to HTMLImageElement decoding when ImageBitmap orientation or codec fails.
    }
  }
  return loadHtmlImage(file);
}

async function loadHtmlImage(file: File): Promise<DecodedImageSource> {
  const objectUrl = URL.createObjectURL(file);
  const img = new Image();
  try {
    await new Promise<void>((resolve, reject) => {
      img.onload = () => resolve();
      img.onerror = () => reject(new Error('브라우저가 이 이미지 파일을 읽지 못했습니다.'));
      img.src = objectUrl;
    });
    return {
      width: img.naturalWidth,
      height: img.naturalHeight,
      draw: (ctx, width, height) => {
        ctx.drawImage(img, 0, 0, width, height);
      },
      release: () => {
        URL.revokeObjectURL(objectUrl);
      },
    };
  } catch (error) {
    URL.revokeObjectURL(objectUrl);
    throw error;
  }
}

interface EncodedCanvasImage {
  bytes: Uint8Array;
  mime: 'image/jpeg' | 'image/png';
}

function canvasHasTransparency(
  ctx: CanvasDrawContext,
  width: number,
  height: number,
): boolean {
  if (typeof ctx.getImageData !== 'function') {
    return true;
  }

  try {
    const { data } = ctx.getImageData(0, 0, width, height);
    for (let i = 3; i < data.length; i += 4) {
      if (data[i] < 255) {
        return true;
      }
    }
    return false;
  } catch {
    return true;
  }
}

function chooseOutputMime(
  ctx: CanvasDrawContext,
  width: number,
  height: number,
  sourceIsPng: boolean,
): 'image/jpeg' | 'image/png' {
  return sourceIsPng && canvasHasTransparency(ctx, width, height) ? 'image/png' : 'image/jpeg';
}

async function encodeCanvasImage(
  source: DecodedImageSource,
  width: number,
  height: number,
  sourceIsPng: boolean,
  jpegQuality: number,
): Promise<EncodedCanvasImage> {
  if (typeof OffscreenCanvas !== 'undefined') {
    const canvas = new OffscreenCanvas(width, height);
    const ctx = sourceIsPng
      ? canvas.getContext('2d', { willReadFrequently: true })
      : canvas.getContext('2d');
    if (!ctx) throw new Error('이미지 캔버스를 초기화할 수 없습니다.');
    source.draw(ctx, width, height);
    const outputMime = chooseOutputMime(ctx, width, height, sourceIsPng);
    const quality = outputMime === 'image/jpeg' ? jpegQuality : undefined;
    const blob = await canvas.convertToBlob({ type: outputMime, quality });
    return {
      bytes: new Uint8Array(await blob.arrayBuffer()),
      mime: outputMime,
    };
  }

  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const ctx = sourceIsPng
    ? canvas.getContext('2d', { willReadFrequently: true })
    : canvas.getContext('2d');
  if (!ctx) throw new Error('이미지 캔버스를 초기화할 수 없습니다.');
  source.draw(ctx, width, height);
  const outputMime = chooseOutputMime(ctx, width, height, sourceIsPng);
  const quality = outputMime === 'image/jpeg' ? jpegQuality : undefined;
  const blob = await new Promise<Blob>((resolve, reject) => {
    canvas.toBlob(
      (result) => {
        if (result) resolve(result);
        else reject(new Error('이미지 인코딩에 실패했습니다.'));
      },
      outputMime,
      quality,
    );
  });
  return {
    bytes: new Uint8Array(await blob.arrayBuffer()),
    mime: outputMime,
  };
}

function resolveExtension(fileName: string, mime: string): string {
  const ext = fileName.split('.').pop()?.toLowerCase() ?? '';
  if (ext === 'jpeg') return 'jpg';
  if (ext) return ext;
  if (mime === 'image/png') return 'png';
  if (mime === 'image/gif') return 'gif';
  if (mime === 'image/bmp') return 'bmp';
  return 'jpg';
}

function replaceFileExtension(fileName: string, nextExt: string): string {
  const baseName = fileName.replace(/\.[^.]+$/, '') || 'image';
  return `${baseName}.${nextExt}`;
}
