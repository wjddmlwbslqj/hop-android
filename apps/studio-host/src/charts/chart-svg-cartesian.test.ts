import { describe, expect, it } from 'vitest';
import { computeValueRange, formatTick } from './chart-svg-cartesian';

const series = (...values: number[][]) => values.map((v, i) => ({ name: `s${i}`, values: v, color: '#000000' }));

describe('computeValueRange (nice axis)', () => {
  it('snaps a 210 maximum to 0..250 in 50s', () => {
    const r = computeValueRange(series([120, 155, 98, 210, 180]));
    expect(r).toEqual({ min: 0, max: 250, span: 250, intervals: 5 });
  });

  it('keeps small integer data readable', () => {
    expect(computeValueRange(series([1, 2, 3]))).toMatchObject({ min: 0, max: 3, intervals: 3 });
    expect(computeValueRange(series([7]))).toMatchObject({ min: 0, max: 8, intervals: 4 });
  });

  it('handles negative and mixed data with a zero-crossing axis', () => {
    expect(computeValueRange(series([30, -20, 45, -10, 25]))).toEqual({ min: -20, max: 60, span: 80, intervals: 4 });
    expect(computeValueRange(series([-5, -1]))).toEqual({ min: -5, max: 0, span: 5, intervals: 5 });
  });

  it('falls back to 0..1 for empty and all-zero data', () => {
    expect(computeValueRange([])).toEqual({ min: 0, max: 1, span: 1, intervals: 4 });
    expect(computeValueRange(series([0, 0]))).toEqual({ min: 0, max: 1, span: 1, intervals: 4 });
  });

  it('supports fractional and very large magnitudes without NaN', () => {
    const frac = computeValueRange(series([0.12, 0.31]));
    expect(frac.max).toBeGreaterThanOrEqual(0.31);
    expect(frac.intervals).toBeLessThanOrEqual(5);
    const big = computeValueRange(series([3_400_000, 9_100_000]));
    expect(big.max).toBeGreaterThanOrEqual(9_100_000);
    expect(Number.isFinite(big.span)).toBe(true);
    expect(big.intervals).toBeLessThanOrEqual(5);
  });

  it('never produces fewer than one interval or a non-positive span', () => {
    for (const data of [[1e-9], [1e12], [-1e-9, 1e-9], [0.5, 0.5], [3, 3, 3]]) {
      const r = computeValueRange(series(data));
      expect(r.span).toBeGreaterThan(0);
      expect(r.intervals).toBeGreaterThanOrEqual(1);
      expect(r.min).toBeLessThanOrEqual(Math.min(0, ...data));
      expect(r.max).toBeGreaterThanOrEqual(Math.max(0, ...data));
    }
  });
});

describe('formatTick', () => {
  it('abbreviates millions and trims decimals', () => {
    expect(formatTick(2_500_000, 5_000_000)).toBe('2.5M');
    expect(formatTick(50, 250)).toBe('50');
    expect(formatTick(0.2, 1)).toBe('0.2');
  });
});
