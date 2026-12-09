import { describe, expect, it } from 'vitest';
import { chartEl, para, run, shapeEl, tableEl, textBox } from '../test-support/deck-fixtures';
import { createTextElement } from './slide-model';
import {
  applyFontFamily,
  applyFontSize,
  clampFontSize,
  DEFAULT_FONT_FAMILY,
  DEFAULT_FONT_SIZE,
  FONT_SIZE_CHOICES,
  formatFontSize,
  MAX_FONT_SIZE,
  MIN_FONT_SIZE,
  parseFontSizeInput,
  readTextStyle,
  sizeChoicesWith,
} from './slide-text-style';

describe('readTextStyle', () => {
  it('reads the first text run and reports mixed family / size', () => {
    const el = createTextElement({
      id: 'a',
      paragraphs: [
        para([run('One', { fontSize: 24, fontFamily: 'Arial', bold: true, strikethrough: true }), run('Two', { fontSize: 18, fontFamily: '바탕' })]),
        para([run('Three', { fontSize: 24, fontFamily: 'Arial' })]),
      ],
    });
    expect(readTextStyle(el)).toEqual({
      family: 'Arial', familyMixed: true, size: 24, sizeMixed: true, bold: true, italic: false, underline: false, strikethrough: true,
    });
  });

  it('uses the defaults for runs without family / size and for an element without text', () => {
    const el = createTextElement({ id: 'a', paragraphs: [{ runs: [{ text: 'x' }] }] });
    expect(readTextStyle(el)).toMatchObject({ family: DEFAULT_FONT_FAMILY, size: DEFAULT_FONT_SIZE, familyMixed: false, sizeMixed: false });
    const empty = createTextElement({ id: 'b', paragraphs: [para([run('', { fontSize: 40, fontFamily: 'Calibri' })])] });
    expect(readTextStyle(empty)).toMatchObject({ family: 'Calibri', size: 40 });
    expect(readTextStyle({ ...empty, paragraphs: [] })).toMatchObject({ family: DEFAULT_FONT_FAMILY, size: DEFAULT_FONT_SIZE });
  });

  it('ignores empty runs when text runs exist and returns null for pictures, tables, charts and null', () => {
    const el = createTextElement({ id: 'a', paragraphs: [para([run('', { fontFamily: 'Arial' }), run('Real', { fontFamily: '바탕' })])] });
    expect(readTextStyle(el)).toMatchObject({ family: '바탕', familyMixed: false });
    expect(readTextStyle(tableEl('t', [['a']]))).toBeNull();
    expect(readTextStyle(chartEl('c'))).toBeNull();
    expect(readTextStyle(null)).toBeNull();
    expect(readTextStyle(shapeEl('s', 'text'))).not.toBeNull();
  });
});

describe('applyFontFamily / applyFontSize', () => {
  it('writes every run of every paragraph and reports whether anything changed', () => {
    const el = textBox('a', ['one', 'two']);
    expect(applyFontFamily(el, '  Pretendard ')).toBe(true);
    expect(el.kind === 'text' && el.paragraphs.every((p) => p.runs.every((r) => r.fontFamily === 'Pretendard'))).toBe(true);
    expect(applyFontFamily(el, 'Pretendard')).toBe(false);
    expect(applyFontSize(el, 30)).toBe(true);
    expect(applyFontSize(el, 30)).toBe(false);
    expect(el.kind === 'text' && el.paragraphs[1].runs[0].fontSize).toBe(30);
  });

  it('is a no-op for other kinds, empty names, NaN and elements without runs', () => {
    expect(applyFontFamily(tableEl('t', [['a']]), 'Arial')).toBe(false);
    expect(applyFontFamily(textBox('a', ['x']), '   ')).toBe(false);
    expect(applyFontSize(textBox('a', ['x']), Number.NaN)).toBe(false);
    expect(applyFontSize(null, 12)).toBe(false);
    const bare = { ...textBox('a', ['x']), paragraphs: [] };
    expect(applyFontFamily(bare, 'Arial')).toBe(false);
  });

  it('clamps sizes', () => {
    expect(clampFontSize(1)).toBe(MIN_FONT_SIZE);
    expect(clampFontSize(9999)).toBe(MAX_FONT_SIZE);
    expect(clampFontSize(10.04)).toBe(10);
    expect(clampFontSize(Number.POSITIVE_INFINITY)).toBe(DEFAULT_FONT_SIZE);
    const el = textBox('a', ['x']);
    applyFontSize(el, 0);
    expect(el.kind === 'text' && el.paragraphs[0].runs[0].fontSize).toBe(MIN_FONT_SIZE);
  });
});

describe('sizeChoicesWith', () => {
  it('keeps the list and merges an odd size in sorted position', () => {
    expect(sizeChoicesWith(null)).toEqual([...FONT_SIZE_CHOICES]);
    expect(sizeChoicesWith(24)).toEqual([...FONT_SIZE_CHOICES]);
    const merged = sizeChoicesWith(27);
    expect(merged.indexOf(27)).toBe(merged.indexOf(28) - 1);
    expect(sizeChoicesWith(Number.NaN)).toEqual([...FONT_SIZE_CHOICES]);
  });
});

describe('parseFontSizeInput / formatFontSize', () => {
  it('reads plain, decimal-comma, full-width and unit-suffixed numbers', () => {
    expect(parseFontSizeInput('18')).toBe(18);
    expect(parseFontSizeInput(' 18.5 ')).toBe(18.5);
    expect(parseFontSizeInput('18,5')).toBe(18.5);
    expect(parseFontSizeInput('\uff11\uff18')).toBe(18);
    expect(parseFontSizeInput('24pt')).toBe(24);
    expect(parseFontSizeInput('24 PX')).toBe(24);
  });

  it('clamps to the supported range', () => {
    expect(parseFontSizeInput('2')).toBe(MIN_FONT_SIZE);
    expect(parseFontSizeInput('999')).toBe(MAX_FONT_SIZE);
  });

  it('rejects hostile / non-numeric input', () => {
    for (const bad of ['', '  ', 'abc', '-5', '0', '1e3', '12px;color:red', '<b>12</b>', '12 34', '1.234', 'NaN', 'Infinity', '\u0000', '1'.repeat(40)]) {
      expect(parseFontSizeInput(bad), JSON.stringify(bad)).toBeNull();
    }
  });

  it('formats without trailing zeros', () => {
    expect(formatFontSize(18)).toBe('18');
    expect(formatFontSize(18.5)).toBe('18.5');
    expect(formatFontSize(18.04)).toBe('18');
  });
});
