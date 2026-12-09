import { describe, expect, it } from 'vitest';
import { roundDecimal } from './rounding';

describe('roundDecimal', () => {
  it('ROUND goes half away from zero for positive and negative numbers', () => {
    expect(roundDecimal(2.5, 0, 'nearest')).toBe(3);
    expect(roundDecimal(-2.5, 0, 'nearest')).toBe(-3);
    expect(roundDecimal(0.5, 0, 'nearest')).toBe(1);
    expect(roundDecimal(-0.5, 0, 'nearest')).toBe(-1);
    expect(roundDecimal(-0.4, 0, 'nearest')).toBe(0);
    expect(Object.is(roundDecimal(-0.4, 0, 'nearest'), -0)).toBe(false);
  });

  it('rounds decimal representations, not binary ones', () => {
    expect(roundDecimal(1.005, 2, 'nearest')).toBe(1.01);
    expect(roundDecimal(-1.005, 2, 'nearest')).toBe(-1.01);
    expect(roundDecimal(2.675, 2, 'nearest')).toBe(2.68);
    expect(roundDecimal(0.285, 2, 'nearest')).toBe(0.29);
    expect(roundDecimal(1.1 * 3, 1, 'up')).toBe(3.3);
  });

  it('supports negative digits', () => {
    expect(roundDecimal(1234.5678, -2, 'nearest')).toBe(1200);
    expect(roundDecimal(-1250, -2, 'nearest')).toBe(-1300);
    expect(roundDecimal(1234, -5, 'nearest')).toBe(0);
    expect(roundDecimal(1234, -3, 'up')).toBe(2000);
  });

  it('ROUNDUP goes away from zero, ROUNDDOWN towards it', () => {
    expect(roundDecimal(2.1, 0, 'up')).toBe(3);
    expect(roundDecimal(-2.1, 0, 'up')).toBe(-3);
    expect(roundDecimal(2.9, 0, 'down')).toBe(2);
    expect(roundDecimal(-2.9, 0, 'down')).toBe(-2);
    expect(roundDecimal(0.0001, 2, 'up')).toBe(0.01);
    expect(roundDecimal(2.675, 2, 'down')).toBe(2.67);
  });

  it('copes with huge and tiny magnitudes and digit counts', () => {
    expect(roundDecimal(1e21, 2, 'nearest')).toBe(1e21);
    expect(roundDecimal(1.5e-7, 7, 'nearest')).toBe(2e-7);
    expect(roundDecimal(123.456, 400, 'nearest')).toBe(123.456);
    expect(roundDecimal(123.456, -400, 'nearest')).toBe(0);
    expect(roundDecimal(Number.POSITIVE_INFINITY, 2, 'nearest')).toBe(Number.POSITIVE_INFINITY);
    expect(roundDecimal(0, 2, 'nearest')).toBe(0);
  });
});
