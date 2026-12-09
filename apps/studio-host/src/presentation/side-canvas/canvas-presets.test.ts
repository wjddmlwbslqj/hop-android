import { describe, expect, it } from 'vitest';
import {
  CANVAS_PRESETS,
  clampCanvasSize,
  clampCanvasUnit,
  DEFAULT_RATIO_ID,
  fitSizeIntoBox,
  isRatioId,
  MAX_CANVAS_UNIT,
  MIN_CANVAS_UNIT,
  presetById,
  ratioIdForCanvas,
  ratioIdForSize,
  ratioLabelFor,
} from './canvas-presets';

describe('canvas presets', () => {
  it('offers banner 3:1, 16:9, 4:3 and square with the labels the carrier stores', () => {
    expect(CANVAS_PRESETS.map((p) => p.ratio)).toEqual(['3:1', '16:9', '4:3', '1:1']);
    for (const preset of CANVAS_PRESETS) {
      const [a, b] = preset.ratio.split(':').map(Number);
      expect(preset.w / preset.h).toBeCloseTo(a / b, 1);
    }
  });

  it('keeps every preset inside the clamp range and the raster budget', () => {
    for (const preset of CANVAS_PRESETS) {
      expect(preset.w).toBeGreaterThanOrEqual(MIN_CANVAS_UNIT);
      expect(preset.w).toBeLessThanOrEqual(MAX_CANVAS_UNIT);
      expect(preset.h).toBeGreaterThanOrEqual(MIN_CANVAS_UNIT);
    }
  });

  it('knows ids and falls back to the default preset for unknown ones', () => {
    expect(isRatioId('banner')).toBe(true);
    expect(isRatioId('huge')).toBe(false);
    expect(isRatioId(undefined)).toBe(false);
    expect(presetById(DEFAULT_RATIO_ID).ratio).toBe('16:9');
    expect(presetById('nope' as never).id).toBe('wide');
  });

  it('clamps hostile sizes', () => {
    expect(clampCanvasUnit(1e9, 300)).toBe(MAX_CANVAS_UNIT);
    expect(clampCanvasUnit(-5, 300)).toBe(MIN_CANVAS_UNIT);
    expect(clampCanvasUnit(Number.NaN, 300)).toBe(300);
    expect(clampCanvasUnit('12' as never, 300)).toBe(300);
    expect(clampCanvasUnit(Infinity, 300)).toBe(300);
    expect(clampCanvasSize(null)).toEqual({ w: 640, h: 360 });
    expect(clampCanvasSize({ w: 5000, h: 10 })).toEqual({ w: MAX_CANVAS_UNIT, h: MIN_CANVAS_UNIT });
  });

  it('maps a stored canvas back to a preset only when label and shape agree', () => {
    expect(ratioIdForCanvas({ w: 660, h: 220, ratio: '3:1' })).toBe('banner');
    expect(ratioIdForCanvas({ w: 640, h: 360, ratio: '4:3' })).toBe('custom');
    expect(ratioIdForCanvas({ w: 640, h: 360, ratio: 'weird' })).toBe('custom');
    expect(ratioIdForCanvas({ w: 600, h: 200, ratio: '3:1' })).toBe('banner');
  });

  it('maps a size to a preset by shape within 3 percent', () => {
    expect(ratioIdForSize({ w: 1280, h: 720 })).toBe('wide');
    expect(ratioIdForSize({ w: 400, h: 300 })).toBe('standard');
    expect(ratioIdForSize({ w: 500, h: 500 })).toBe('square');
    expect(ratioIdForSize({ w: 500, h: 400 })).toBe('custom');
  });

  it('labels carrier ratios', () => {
    expect(ratioLabelFor('square')).toBe('1:1');
    expect(ratioLabelFor('custom')).toBe('custom');
  });

  it('fits a size into a box without enlarging beyond maxScale', () => {
    expect(fitSizeIntoBox({ w: 640, h: 360 }, { w: 320, h: 320 })).toEqual({ w: 320, h: 180, scale: 0.5 });
    expect(fitSizeIntoBox({ w: 640, h: 360 }, { w: 2000, h: 2000 })).toEqual({ w: 640, h: 360, scale: 1 });
    expect(fitSizeIntoBox({ w: 640, h: 360 }, { w: 2000, h: 2000 }, 1.5).scale).toBe(1.5);
    expect(fitSizeIntoBox({ w: 0, h: 360 }, { w: 100, h: 100 })).toEqual({ w: 0, h: 0, scale: 0 });
    expect(fitSizeIntoBox({ w: 640, h: 360 }, { w: -1, h: 100 }).scale).toBe(0);
  });
});
