import { describe, expect, it } from 'vitest';
import { computeRasterSize, cssGradientLine, RasterError, rotatedBounds } from './raster-math';

describe('computeRasterSize', () => {
  it('scales normally below the limits', () => {
    expect(computeRasterSize(960, 540, 2)).toMatchObject({ pxW: 1920, pxH: 1080, clamped: false, scaleX: 2, scaleY: 2 });
    expect(computeRasterSize(960, 540, 3)).toMatchObject({ pxW: 2880, pxH: 1620 });
    expect(computeRasterSize(600, 600, 3)).toMatchObject({ pxW: 1800, pxH: 1800 });
  });

  it('clamps the longest side to 4096', () => {
    const size = computeRasterSize(960, 320, 10);
    expect(size.pxW).toBe(4096);
    expect(size.pxH).toBe(Math.round(320 * (4096 / 960)));
    expect(size.clamped).toBe(true);
  });

  it('clamps the pixel count to 16.7 megapixels on square canvases', () => {
    const size = computeRasterSize(4000, 4000, 4);
    expect(size.pxW * size.pxH).toBeLessThanOrEqual(16_777_216);
    expect(size.pxW).toBeLessThanOrEqual(4096);
    expect(size.pxW).toBe(size.pxH);
  });

  it('never exceeds either limit for awkward sizes', () => {
    for (const [w, h, s] of [[1234.5, 987.6, 7], [10, 5000, 3], [5000, 10, 3], [333, 777, 9], [4096, 4096, 1]] as const) {
      const r = computeRasterSize(w, h, s);
      expect(r.pxW).toBeLessThanOrEqual(4096);
      expect(r.pxH).toBeLessThanOrEqual(4096);
      expect(r.pxW * r.pxH).toBeLessThanOrEqual(16_777_216);
      expect(r.pxW).toBeGreaterThanOrEqual(1);
      expect(r.pxH).toBeGreaterThanOrEqual(1);
    }
  });

  it('honors custom limits and falls back to scale 1 for bad scales', () => {
    expect(computeRasterSize(100, 100, 5, { maxSide: 200, maxPixels: 1e9 })).toMatchObject({ pxW: 200, pxH: 200 });
    expect(computeRasterSize(100, 50, Number.NaN)).toMatchObject({ pxW: 100, pxH: 50 });
    expect(computeRasterSize(100, 50, -2)).toMatchObject({ pxW: 100, pxH: 50 });
  });

  it('throws typed errors for unusable sizes', () => {
    for (const [w, h] of [[0, 10], [10, 0], [-1, 5], [Number.NaN, 5], [5, Number.POSITIVE_INFINITY]] as const) {
      try {
        computeRasterSize(w, h);
        expect.unreachable();
      } catch (error) {
        expect(error).toBeInstanceOf(RasterError);
        expect((error as RasterError).code).toBe('bad-size');
      }
    }
  });
});

describe('cssGradientLine', () => {
  it('follows CSS angle semantics', () => {
    const toRight = cssGradientLine(200, 100, 90);
    expect(toRight.x0).toBeCloseTo(0);
    expect(toRight.x1).toBeCloseTo(200);
    expect(toRight.y0).toBeCloseTo(50);
    const toTop = cssGradientLine(200, 100, 0);
    expect(toTop.y0).toBeCloseTo(100);
    expect(toTop.y1).toBeCloseTo(0);
    const toBottom = cssGradientLine(200, 100, 180);
    expect(toBottom.y0).toBeCloseTo(0);
    expect(toBottom.y1).toBeCloseTo(100);
  });

  it('135deg on a square runs corner to corner (top-left to bottom-right)', () => {
    const l = cssGradientLine(100, 100, 135);
    expect(l.x0).toBeCloseTo(0);
    expect(l.y0).toBeCloseTo(0);
    expect(l.x1).toBeCloseTo(100);
    expect(l.y1).toBeCloseTo(100);
  });
});

describe('rotatedBounds', () => {
  it('is the identity without rotation and swaps extents at 90 degrees', () => {
    expect(rotatedBounds({ x: 10, y: 20, w: 100, h: 40 }, 0)).toEqual({ x: 10, y: 20, w: 100, h: 40 });
    const r = rotatedBounds({ x: 0, y: 0, w: 100, h: 40 }, 90);
    expect(r.w).toBeCloseTo(40);
    expect(r.h).toBeCloseTo(100);
    expect(r.x + r.w / 2).toBeCloseTo(50);
    expect(r.y + r.h / 2).toBeCloseTo(20);
  });

  it('grows to the diagonal-based extents at 45 degrees', () => {
    const r = rotatedBounds({ x: 0, y: 0, w: 100, h: 100 }, 45);
    expect(r.w).toBeCloseTo(141.42, 1);
    expect(r.h).toBeCloseTo(141.42, 1);
  });
});
