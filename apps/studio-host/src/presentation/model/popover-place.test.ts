import { describe, expect, it } from 'vitest';
import { placePopover, type Box } from './popover-place';

const viewport = (width: number, height: number, left = 0, top = 0): Box => ({ left, top, width, height });
const anchor = (left: number, top: number, width = 120, height = 30): Box => ({ left, top, width, height });

describe('placePopover', () => {
  it('opens below the anchor when there is room', () => {
    const p = placePopover(anchor(100, 80), viewport(1200, 800), { width: 300, maxHeight: 360 });
    expect(p.placement).toBe('below');
    expect(p.edge).toBe(80 + 30 + 4);
    expect(p.left).toBe(100);
    expect(p.width).toBe(300);
    expect(p.maxHeight).toBe(360);
  });

  it('flips above when the room below is too small and the room above is larger', () => {
    const p = placePopover(anchor(100, 700), viewport(1200, 800), { width: 300, maxHeight: 360 });
    expect(p.placement).toBe('above');
    expect(p.edge).toBe(696);
    expect(p.maxHeight).toBeLessThanOrEqual(360);
    expect(p.maxHeight).toBeGreaterThan(300);
  });

  it('stays below when both sides are tight but below is not smaller', () => {
    const p = placePopover(anchor(10, 40), viewport(400, 200), { width: 300, maxHeight: 360 });
    expect(p.placement).toBe('below');
    expect(p.maxHeight).toBeGreaterThanOrEqual(80);
  });

  it('clamps horizontally into the viewport and narrows on a phone', () => {
    const right = placePopover(anchor(1150, 80), viewport(1200, 800), { width: 300, maxHeight: 360 });
    expect(right.left + right.width).toBeLessThanOrEqual(1200 - 8);
    const phone = placePopover(anchor(300, 80), viewport(390, 844), { width: 320, maxHeight: 360 });
    expect(phone.width).toBeLessThanOrEqual(390 - 16);
    expect(phone.left).toBeGreaterThanOrEqual(8);
    expect(phone.left + phone.width).toBeLessThanOrEqual(390 - 8);
  });

  it('respects the visual viewport offset (soft keyboard / pinch zoom)', () => {
    const p = placePopover(anchor(40, 400), viewport(390, 300, 0, 380), { width: 320, maxHeight: 360 });
    expect(p.edge).toBeGreaterThanOrEqual(380);
    expect(p.placement === 'below' ? p.edge + p.maxHeight : p.edge).toBeLessThanOrEqual(380 + 300);
  });

  it('survives NaN geometry', () => {
    const p = placePopover(anchor(Number.NaN, Number.NaN, Number.NaN, Number.NaN), viewport(Number.NaN, Number.NaN), { width: 300, maxHeight: 360 });
    for (const n of [p.left, p.width, p.maxHeight, p.edge]) expect(Number.isFinite(n)).toBe(true);
  });
});
