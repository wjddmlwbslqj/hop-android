import { describe, expect, it } from 'vitest';
import { pickTouchHandle } from './object-pointer';

describe('pickTouchHandle', () => {
  const large = { midX: 200, midY: 200, w: 200, h: 150 };
  // A zoomed-out inline picture on a phone (120x90 page px at 47%).
  const small = { midX: 100, midY: 100, w: 56, h: 42 };

  it('grabs handles within a finger radius, also just outside the box', () => {
    expect(pickTouchHandle(100, 125, large, 0)).toBe('nw');
    expect(pickTouchHandle(200, 118, large, 0)).toBe('n');
    expect(pickTouchHandle(312, 280, large, 0)).toBe('se');
    expect(pickTouchHandle(200, 200, large, 0)).toBeNull();
  });

  it('keeps the centre of a small picture a move instead of a resize', () => {
    expect(pickTouchHandle(100, 100, small, 0)).toBeNull();
    expect(pickTouchHandle(103, 95, small, 0)).toBeNull();
    expect(pickTouchHandle(100, 80, small, 0)).toBe('n');
    expect(pickTouchHandle(128, 121, small, 0)).toBe('se');
  });

  it('follows the rotation of the box', () => {
    // Rotated 90 degrees: the local "n" handle sits on the screen's right side.
    expect(pickTouchHandle(275, 200, large, 90)).toBe('n');
  });
});
