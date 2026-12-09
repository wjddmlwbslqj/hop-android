import { describe, expect, it } from 'vitest';
import {
  INK_DARK,
  INK_LIGHT,
  contrastRatio,
  ensureContrast,
  parseColor,
  pickReadableTextColor,
  relativeLuminance,
  toHex,
} from './contrast';

describe('contrast helpers', () => {
  it('parses hex, short hex and rgb() and rejects names', () => {
    expect(parseColor('#FFFFFF')).toEqual({ r: 255, g: 255, b: 255 });
    expect(parseColor('#0f0')).toEqual({ r: 0, g: 255, b: 0 });
    expect(parseColor('rgb(16, 124, 65)')).toEqual({ r: 16, g: 124, b: 65 });
    expect(parseColor('red')).toBeNull();
    expect(parseColor(undefined)).toBeNull();
    expect(parseColor('var(--x)')).toBeNull();
  });

  it('computes WCAG luminance and ratio', () => {
    expect(relativeLuminance({ r: 0, g: 0, b: 0 })).toBe(0);
    expect(relativeLuminance({ r: 255, g: 255, b: 255 })).toBeCloseTo(1, 5);
    expect(contrastRatio('#000000', '#ffffff')).toBeCloseTo(21, 3);
    expect(contrastRatio('#777777', '#ffffff')).toBeCloseTo(4.48, 1);
    expect(contrastRatio('nope', '#ffffff')).toBeNull();
  });

  it('round-trips toHex with clamping', () => {
    expect(toHex({ r: 300, g: -4, b: 15.6 })).toBe('#ff0010');
  });

  describe('pickReadableTextColor', () => {
    it('uses dark ink on light fills and light ink on dark fills', () => {
      expect(pickReadableTextColor('#fef08a')).toBe(INK_DARK);
      expect(pickReadableTextColor('#ffffff')).toBe(INK_DARK);
      expect(pickReadableTextColor('#e8f5e9')).toBe(INK_DARK);
      expect(pickReadableTextColor('#107c41')).toBe(INK_LIGHT);
      expect(pickReadableTextColor('#1e293b')).toBe(INK_LIGHT);
      expect(pickReadableTextColor('#000000')).toBe(INK_LIGHT);
    });

    it('picks the better of the two inks for every fill the color input can produce (worst case is a mid tone)', () => {
      for (let r = 0; r <= 255; r += 51) {
        for (let g = 0; g <= 255; g += 51) {
          for (let b = 0; b <= 255; b += 51) {
            const bg = toHex({ r, g, b });
            const ink = pickReadableTextColor(bg);
            const other = ink === INK_DARK ? INK_LIGHT : INK_DARK;
            expect(contrastRatio(ink, bg) ?? 0, `${bg} -> ${ink}`).toBeGreaterThanOrEqual(contrastRatio(other, bg) ?? 0);
            expect(contrastRatio(ink, bg) ?? 0, `${bg} -> ${ink}`).toBeGreaterThanOrEqual(4.2);
          }
        }
      }
    });

    it('falls back to the dark ink for an unknown background and honours custom inks', () => {
      expect(pickReadableTextColor('papayawhip')).toBe(INK_DARK);
      expect(pickReadableTextColor(undefined)).toBe(INK_DARK);
      expect(pickReadableTextColor('#000000', { light: '#ffeedd' })).toBe('#ffeedd');
    });
  });

  describe('ensureContrast', () => {
    const dark = '#2f343c';

    it('keeps a color that already reads', () => {
      expect(ensureContrast('#eef1f5', dark)).toBe('#eef1f5');
      expect(ensureContrast('#ffffff', dark)).toBe('#ffffff');
    });

    it('lifts near-black text on a dark surface and reaches the ratio', () => {
      const lifted = ensureContrast('#111827', dark);
      expect(lifted).not.toBe('#111827');
      expect(contrastRatio(lifted, dark) ?? 0).toBeGreaterThanOrEqual(4.5);
    });

    it('keeps the hue family: a dark red stays red-dominant', () => {
      const lifted = parseColor(ensureContrast('#7f1d1d', dark));
      expect(lifted).not.toBeNull();
      expect(lifted!.r).toBeGreaterThan(lifted!.g);
      expect(lifted!.r).toBeGreaterThan(lifted!.b);
      expect(contrastRatio(toHex(lifted!), dark) ?? 0).toBeGreaterThanOrEqual(4.5);
    });

    it('moves toward black on a light surface', () => {
      const darker = ensureContrast('#ffff99', '#ffffff');
      expect(contrastRatio(darker, '#ffffff') ?? 0).toBeGreaterThanOrEqual(4.5);
    });

    it('returns unparsable input unchanged', () => {
      expect(ensureContrast('red', dark)).toBe('red');
      expect(ensureContrast('#ff0000', 'var(--x)')).toBe('#ff0000');
    });
  });
});
