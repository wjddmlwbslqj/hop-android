import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { computeScaledDimensions, optimizeImageForDocument } from './image-optimizer';

function fakeFile(bytes: number[], name: string, type: string): File {
  const payload = new Uint8Array(bytes);
  return {
    name,
    type,
    size: payload.byteLength,
    arrayBuffer: async () => payload.slice().buffer,
  } as unknown as File;
}

describe('image-optimizer', () => {
  const originalCreateImageBitmap = globalThis.createImageBitmap;
  const originalOffscreenCanvas = globalThis.OffscreenCanvas;

  beforeEach(() => {
    vi.restoreAllMocks();
  });

  afterEach(() => {
    if (originalCreateImageBitmap) {
      globalThis.createImageBitmap = originalCreateImageBitmap;
    } else {
      delete (globalThis as { createImageBitmap?: unknown }).createImageBitmap;
    }
    if (originalOffscreenCanvas) {
      globalThis.OffscreenCanvas = originalOffscreenCanvas;
    } else {
      delete (globalThis as { OffscreenCanvas?: unknown }).OffscreenCanvas;
    }
  });

  it('computes proportional scaled dimensions within maxEdgePx', () => {
    expect(computeScaledDimensions(4000, 3000, 1600)).toEqual({ width: 1600, height: 1200 });
    expect(computeScaledDimensions(1000, 2000, 1600)).toEqual({ width: 800, height: 1600 });
    expect(computeScaledDimensions(800, 600, 1600)).toEqual({ width: 800, height: 600 });
  });

  it('preserves animated GIF bytes without re-encoding and closes decoded bitmap', async () => {
    const close = vi.fn();
    globalThis.createImageBitmap = vi.fn().mockResolvedValue({ width: 400, height: 300, close });
    const file = fakeFile([1, 2, 3, 4], 'anim.gif', 'image/gif');

    const prepared = await optimizeImageForDocument(file);

    expect(globalThis.createImageBitmap).toHaveBeenCalledWith(file, {
      imageOrientation: 'from-image',
    });
    expect(close).toHaveBeenCalledOnce();
    expect(prepared.ext).toBe('gif');
    expect(prepared.fileName).toBe('anim.gif');
    expect(prepared.wasOptimized).toBe(false);
    expect(Array.from(prepared.data)).toEqual([1, 2, 3, 4]);
  });

  it('passes through small PNG files within maxEdgePx without re-encoding', async () => {
    const close = vi.fn();
    globalThis.createImageBitmap = vi.fn().mockResolvedValue({ width: 640, height: 480, close });
    const file = fakeFile([9, 8, 7], 'diagram.png', 'image/png');

    const prepared = await optimizeImageForDocument(file, {
      maxEdgePx: 1600,
      maxPassthroughBytes: 512 * 1024,
    });

    expect(close).toHaveBeenCalledOnce();
    expect(prepared.ext).toBe('png');
    expect(prepared.width).toBe(640);
    expect(prepared.height).toBe(480);
    expect(prepared.wasOptimized).toBe(false);
    expect(Array.from(prepared.data)).toEqual([9, 8, 7]);
  });

  it('resizes oversized JPEG/WebP/HEIC photos via OffscreenCanvas with EXIF-upright bitmap', async () => {
    const close = vi.fn();
    const drawImage = vi.fn();
    const convertToBlob = vi.fn().mockResolvedValue({
      arrayBuffer: async () => new Uint8Array([42, 43, 44]).buffer,
    });

    globalThis.createImageBitmap = vi.fn().mockResolvedValue({ width: 4032, height: 3024, close });
    globalThis.OffscreenCanvas = vi.fn(function FakeOffscreenCanvas(
      this: { width: number; height: number; getContext: () => unknown; convertToBlob: typeof convertToBlob },
      width: number,
      height: number,
    ) {
      this.width = width;
      this.height = height;
      this.getContext = () => ({ drawImage });
      this.convertToBlob = convertToBlob;
    }) as unknown as typeof OffscreenCanvas;

    const file = fakeFile(new Array(2048).fill(1), 'IMG_001.heic', 'image/heic');
    const prepared = await optimizeImageForDocument(file, { maxEdgePx: 1600, jpegQuality: 0.85 });

    expect(drawImage).toHaveBeenCalledWith(expect.anything(), 0, 0, 1600, 1200);
    expect(convertToBlob).toHaveBeenCalledWith({ type: 'image/jpeg', quality: 0.85 });
    expect(close).toHaveBeenCalledOnce();
    expect(prepared.ext).toBe('jpg');
    expect(prepared.fileName).toBe('IMG_001.jpg');
    expect(prepared.width).toBe(1600);
    expect(prepared.height).toBe(1200);
    expect(prepared.wasOptimized).toBe(true);
    expect(Array.from(prepared.data)).toEqual([42, 43, 44]);
  });

  it('converts opaque oversized PNG screenshots to JPEG while preserving transparent PNGs', async () => {
    const close = vi.fn();
    const drawImage = vi.fn();
    const convertToBlob = vi.fn().mockResolvedValue({
      arrayBuffer: async () => new Uint8Array([77, 78, 79]).buffer,
    });
    let nextAlpha = 255;
    const getImageData = vi.fn(() => ({
      data: new Uint8ClampedArray([10, 20, 30, 255, 40, 50, 60, nextAlpha]),
    }));

    globalThis.createImageBitmap = vi.fn().mockResolvedValue({ width: 4032, height: 3024, close });
    globalThis.OffscreenCanvas = vi.fn(function FakeOffscreenCanvas(
      this: { width: number; height: number; getContext: () => unknown; convertToBlob: typeof convertToBlob },
      width: number,
      height: number,
    ) {
      this.width = width;
      this.height = height;
      this.getContext = () => ({ drawImage, getImageData });
      this.convertToBlob = convertToBlob;
    }) as unknown as typeof OffscreenCanvas;

    const opaqueFile = new File([new Uint8Array([1, 2, 3])], 'screenshot.png', { type: 'image/png' });
    const opaqueResult = await optimizeImageForDocument(opaqueFile);

    expect(convertToBlob).toHaveBeenLastCalledWith({
      type: 'image/jpeg',
      quality: expect.any(Number),
    });
    expect(opaqueResult.ext).toBe('jpg');
    expect(opaqueResult.fileName).toBe('screenshot.jpg');
    expect(opaqueResult.wasOptimized).toBe(true);
    expect(Array.from(opaqueResult.data)).toEqual([77, 78, 79]);

    nextAlpha = 0;
    const transparentFile = new File([new Uint8Array([1, 2, 3])], 'logo.png', { type: 'image/png' });
    const transparentResult = await optimizeImageForDocument(transparentFile);

    expect(convertToBlob).toHaveBeenLastCalledWith({
      type: 'image/png',
      quality: undefined,
    });
    expect(transparentResult.ext).toBe('png');
    expect(transparentResult.fileName).toBe('logo.png');
    expect(transparentResult.wasOptimized).toBe(true);
    expect(Array.from(transparentResult.data)).toEqual([77, 78, 79]);
  });
});
