import { describe, expect, it } from 'vitest';
import type { TextParagraph } from '../model/slide-model';
import { collectFontFamilies, fontString, layoutParagraphs, type TextLayoutOptions } from './slide-text-layout';

const measure = (text: string) => Array.from(text).length * 10;

function para(text: string, extra: Partial<TextParagraph> = {}, run: Partial<TextParagraph['runs'][number]> = {}): TextParagraph {
  return { runs: [{ text, fontSize: 16, ...run }], lineHeight: 1.25, ...extra };
}

/** avail = width - 2*8 padding. */
function opts(availChars: number, extra: Partial<TextLayoutOptions> = {}): TextLayoutOptions {
  return { width: availChars * 10 + 16, height: 200, verticalAlign: 'top', defaultColor: '#111111', ...extra };
}

const lineTexts = (r: ReturnType<typeof layoutParagraphs>) => r.lines.map((l) => l.runs.map((x) => x.text).join(''));

describe('layoutParagraphs wrapping', () => {
  it('lays out a single line at the padding origin', () => {
    const r = layoutParagraphs([para('Hello')], opts(20), measure);
    expect(lineTexts(r)).toEqual(['Hello']);
    expect(r.lines[0].runs[0].x).toBe(8);
    expect(r.lines[0].runs[0].width).toBe(50);
    expect(r.lines[0].height).toBe(20); // 16 * 1.25
  });

  it('wraps at spaces and drops the space at the wrap point', () => {
    const r = layoutParagraphs([para('aaaa bbbb cccc')], opts(10), measure);
    expect(lineTexts(r)).toEqual(['aaaa bbbb', 'cccc']);
  });

  it('breaks a word wider than the line per character', () => {
    const r = layoutParagraphs([para('abcdefghijklmnop')], opts(10), measure);
    expect(lineTexts(r)).toEqual(['abcdefghij', 'klmnop']);
  });

  it('moves a long word to its own line before splitting it', () => {
    const r = layoutParagraphs([para('ab abcdefghijklmn')], opts(10), measure);
    expect(lineTexts(r)).toEqual(['ab', 'abcdefghij', 'klmn']);
  });

  it('wraps Korean text between any two syllables', () => {
    const r = layoutParagraphs([para('가나다라마바사')], opts(3), measure);
    expect(lineTexts(r)).toEqual(['가나다', '라마바', '사']);
  });

  it('wraps Korean at spaces first and keeps word order', () => {
    const r = layoutParagraphs([para('안녕하세요 세계입니다')], opts(5), measure);
    expect(lineTexts(r)).toEqual(['안녕하세요', '세계입니다']);
  });

  it('does not start a line with closing punctuation and does not end one with an opening bracket', () => {
    const closing = layoutParagraphs([para('가나다라.')], opts(4), measure);
    expect(lineTexts(closing)).toEqual(['가나다', '라.']);
    const opening = layoutParagraphs([para('가나다(라')], opts(4), measure);
    expect(lineTexts(opening)).toEqual(['가나다', '(라']);
  });

  it('breaks between digits and Hangul like browsers do', () => {
    const r = layoutParagraphs([para('2024년도')], opts(4), measure);
    expect(lineTexts(r)).toEqual(['2024', '년도']);
  });

  it('collapses whitespace and strips leading/trailing spaces', () => {
    const r = layoutParagraphs([para('  a   b \n c  ')], opts(20), measure);
    expect(lineTexts(r)).toEqual(['a b c']);
  });

  it('keeps an empty paragraph as one line and treats an empty run as a no-break space', () => {
    const r = layoutParagraphs([para(''), para('x')], opts(20), measure);
    expect(r.lines).toHaveLength(2);
    expect(r.lines[0].runs[0].text).toBe(' ');
    const none = layoutParagraphs([{ runs: [], lineHeight: 1.25 }], opts(20), measure);
    expect(none.lines).toHaveLength(1);
    expect(none.lines[0].runs).toHaveLength(0);
    expect(none.lines[0].height).toBe(20);
  });

  it('terminates when the box is narrower than one glyph', () => {
    const r = layoutParagraphs([para('가나다')], { ...opts(1), width: 4 }, measure);
    expect(lineTexts(r)).toEqual(['가', '나', '다']);
  });
});

describe('layoutParagraphs runs, bullets and alignment', () => {
  it('builds one placed run per style and measures them in order', () => {
    const p: TextParagraph = {
      runs: [
        { text: 'ab', fontSize: 16, bold: true, color: '#ff0000' },
        { text: 'cd', fontSize: 20, italic: true, underline: true, fontFamily: 'Foo "Bar"' },
      ],
    };
    const r = layoutParagraphs([p], opts(20, { baseFontFamily: 'sans-serif' }), measure);
    const [first, second] = r.lines[0].runs;
    expect(first).toMatchObject({ text: 'ab', x: 8, width: 20, color: '#ff0000', size: 16 });
    expect(first.font).toBe('700 16px sans-serif');
    expect(second).toMatchObject({ text: 'cd', x: 28, underline: true, size: 20, color: '#111111' });
    expect(second.font).toBe('italic 20px "Foo Bar", serif');
    expect(r.lines[0].height).toBe(25); // tallest run 20 * 1.25
  });

  it('merges nothing across different styles but joins equal-style glyphs', () => {
    const r = layoutParagraphs([para('hello world')], opts(30), measure);
    expect(r.lines[0].runs).toHaveLength(1);
  });

  it('prefixes bullets and numbers (number = paragraph index + 1, like the DOM)', () => {
    const r = layoutParagraphs([para('one', { bullet: 'bullet' }), para('two', { bullet: 'number' }), para('three', { bullet: 'number' })], opts(30), measure);
    expect(lineTexts(r)).toEqual(['• one', '2. two', '3. three']);
  });

  it('colors bullets with the bulletColor option, else the first run color', () => {
    const base = para('x', { bullet: 'bullet' }, { color: '#00ff00' });
    expect(layoutParagraphs([base], opts(30), measure).lines[0].runs[0].color).toBe('#00ff00');
    expect(layoutParagraphs([base], opts(30, { bulletColor: '#123456' }), measure).lines[0].runs[0].color).toBe('#123456');
  });

  it('aligns lines center/right and never shifts an overflowing line left of the padding', () => {
    const centered = layoutParagraphs([para('abcd', { align: 'center' })], opts(10), measure);
    expect(centered.lines[0].runs[0].x).toBe(8 + 30);
    const right = layoutParagraphs([para('abcd', { align: 'right' })], opts(10), measure);
    expect(right.lines[0].runs[0].x).toBe(8 + 60);
    const overflow = layoutParagraphs([para('abcdefghijkl', { align: 'center' })], opts(10), measure);
    expect(overflow.lines[0].runs[0].x).toBe(8);
  });

  it('stacks paragraphs with a 3px gap and honors vertical alignment', () => {
    const top = layoutParagraphs([para('a'), para('b')], opts(10, { height: 100 }), measure);
    expect(top.lines.map((l) => l.top)).toEqual([6, 6 + 20 + 3]);
    expect(top.contentHeight).toBe(46);
    const middle = layoutParagraphs([para('a'), para('b')], opts(10, { height: 100, verticalAlign: 'middle' }), measure);
    expect(middle.lines[0].top).toBe(6 + (100 - 12 - 46) / 2);
    const bottom = layoutParagraphs([para('a'), para('b')], opts(10, { height: 100, verticalAlign: 'bottom' }), measure);
    expect(bottom.lines[0].top).toBe(6 + (100 - 12 - 46));
  });

  it('places the baseline inside the half-leading adjusted line box', () => {
    const r = layoutParagraphs([para('a')], opts(10), measure, () => ({ ascent: 12, descent: 4 }));
    // line height 20, content 16 -> half leading 2 -> baseline = top + 2 + 12
    expect(r.lines[0].baseline).toBe(6 + 2 + 12);
  });

  it('uses the inherited base size as a line strut and as default run size', () => {
    const r = layoutParagraphs([para('a', {}, { fontSize: 10 })], opts(10, { baseFontSize: 16 }), measure);
    expect(r.lines[0].height).toBe(20);
    const noSize = layoutParagraphs([{ runs: [{ text: 'a' }] }], opts(10, { baseFontSize: 14 }), measure);
    expect(noSize.lines[0].runs[0].size).toBe(14);
  });

  it('respects the border inset', () => {
    const r = layoutParagraphs([para('a')], { ...opts(10), inset: 2 }, measure);
    expect(r.lines[0].runs[0].x).toBe(10);
    expect(r.lines[0].top).toBe(8);
  });

  it('handles surrogate pairs as one glyph', () => {
    const r = layoutParagraphs([para('😀😀😀')], opts(2), measure);
    expect(lineTexts(r)).toEqual(['😀😀', '😀']); // measured per code point, never split inside a pair
  });
});

describe('font helpers', () => {
  it('builds CSS font shorthands and collects families', () => {
    expect(fontString({ text: '', bold: true, italic: true, fontSize: 18, fontFamily: 'Pretendard' }, 16, 'serif')).toBe('italic 700 18px "Pretendard", serif');
    expect(fontString({ text: '' }, 16, 'serif')).toBe('16px serif');
    const fams = collectFontFamilies([para('a', {}, { fontFamily: 'A' }), para('b', {}, { fontFamily: 'B' }), para('c')]);
    expect([...fams]).toEqual(['A', 'B']);
  });
});
