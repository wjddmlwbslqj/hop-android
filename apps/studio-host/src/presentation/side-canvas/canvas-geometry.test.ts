import { describe, expect, it } from 'vitest';
import { createShapeElement, type SlideElement } from '../model/slide-model';
import { getSlideTheme } from '../model/themes';
import {
  elementBounds,
  FIT_MARGIN,
  fitElementsIntoCanvas,
  isInside,
  keepAllReachable,
  keepReachable,
  MIN_VISIBLE,
  unionBounds,
} from './canvas-geometry';

function box(x: number, y: number, w: number, h: number, extra: Partial<SlideElement> = {}): SlideElement {
  return createShapeElement('rect', getSlideTheme('clean'), { x, y, w, h, ...extra } as never);
}

const SIZE = { w: 640, h: 360 };

describe('canvas geometry', () => {
  it('computes rotated bounds and unions', () => {
    const rotated = elementBounds({ x: 100, y: 100, w: 100, h: 20, rotation: 90 });
    expect(rotated.w).toBeCloseTo(20, 3);
    expect(rotated.h).toBeCloseTo(100, 3);
    expect(unionBounds([])).toBeNull();
    expect(unionBounds([{ x: 0, y: 0, w: 10, h: 10 }, { x: 20, y: 5, w: 10, h: 10 }])).toEqual({ x: 0, y: 0, w: 30, h: 15 });
  });

  it('survives non-finite geometry', () => {
    const b = elementBounds({ x: Number.NaN, y: Infinity, w: -5, h: Number.NaN, rotation: Number.NaN });
    expect(Number.isFinite(b.x) && Number.isFinite(b.y) && Number.isFinite(b.w) && Number.isFinite(b.h)).toBe(true);
  });

  it('keeps a stray element grabbable on every side', () => {
    const left = box(-500, 100, 100, 60);
    expect(keepReachable(left, SIZE)).toBe(true);
    expect(left.x + left.w).toBeGreaterThanOrEqual(MIN_VISIBLE);
    const bottomRight = box(2000, 2000, 100, 60);
    keepReachable(bottomRight, SIZE);
    expect(bottomRight.x).toBeLessThanOrEqual(SIZE.w - MIN_VISIBLE);
    expect(bottomRight.y).toBeLessThanOrEqual(SIZE.h - MIN_VISIBLE);
    const fine = box(10, 10, 100, 60);
    expect(keepReachable(fine, SIZE)).toBe(false);
    expect(keepAllReachable([box(-900, 0, 50, 50), fine, box(0, 9000, 50, 50)], SIZE)).toBe(2);
  });

  it('keeps small elements fully reachable', () => {
    const tiny = box(-100, 10, 10, 10);
    keepReachable(tiny, SIZE);
    expect(tiny.x).toBeGreaterThanOrEqual(0);
  });

  it('leaves content that already fits alone', () => {
    const els = [box(20, 20, 100, 60), box(300, 200, 100, 60)];
    expect(fitElementsIntoCanvas(els, SIZE)).toBe(false);
    expect(els[0].x).toBe(20);
    expect(fitElementsIntoCanvas([], SIZE)).toBe(false);
  });

  it('scales content uniformly into a shorter canvas and keeps text readable', () => {
    const a = box(20, 20, 200, 100);
    const b = box(400, 300, 200, 100);
    for (const el of [a, b]) {
      if (el.kind === 'shape') el.paragraphs = [{ runs: [{ text: 'x', fontSize: 20 }] }];
    }
    const banner = { w: 660, h: 220 };
    expect(fitElementsIntoCanvas([a, b], banner)).toBe(true);
    const union = unionBounds([a, b].map(elementBounds))!;
    expect(isInside(union, banner)).toBe(true);
    expect(union.x).toBeGreaterThanOrEqual(FIT_MARGIN - 1);
    expect(union.y).toBeGreaterThanOrEqual(FIT_MARGIN - 1);
    expect(a.w / a.h).toBeCloseTo(2, 0);
    if (a.kind === 'shape') expect(a.paragraphs[0].runs[0].fontSize).toBeLessThan(20);
    if (a.kind === 'shape') expect(a.paragraphs[0].runs[0].fontSize).toBeGreaterThanOrEqual(6);
  });

  it('is idempotent: a second fit after the first changes nothing', () => {
    const els = [box(20, 20, 300, 300), box(500, 100, 100, 200)];
    const banner = { w: 660, h: 220 };
    fitElementsIntoCanvas(els, banner);
    const snapshot = JSON.stringify(els);
    expect(fitElementsIntoCanvas(els, banner)).toBe(false);
    expect(JSON.stringify(els)).toBe(snapshot);
  });

  it('never grows content when the canvas gets bigger, only shifts what pokes out', () => {
    const els = [box(500, 200, 100, 100)];
    expect(fitElementsIntoCanvas(els, { w: 460, h: 460 })).toBe(true);
    expect(els[0].w).toBe(100);
    expect(isInside(elementBounds(els[0]), { w: 460, h: 460 })).toBe(true);
  });

  it('keeps a rotated element inside after fitting', () => {
    const el = box(300, 100, 300, 40, { rotation: 45 });
    fitElementsIntoCanvas([el], { w: 460, h: 460 });
    expect(isInside(elementBounds(el), { w: 460, h: 460 })).toBe(true);
  });
});
