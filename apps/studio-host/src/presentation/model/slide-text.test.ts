import { describe, expect, it } from 'vitest';
import {
  bodyTextElements, cleanText, codePointLength, deriveSlideTitle, findTitleElement, firstLine, isPlaceholderSlideTitle,
  readingOrder, splitLongText, splitSentences, stripGlyphMarker, stripListMarker,
} from './slide-text';
import { bodyBox, para, run, slideOf, textBox, titleBox } from '../test-support/deck-fixtures';

describe('slide-text: title detection', () => {
  it('prefers a named title element, never a subtitle', () => {
    const slide = slideOf('s', '라벨', [
      textBox('sub', ['부제목 텍스트'], { name: '부제목', y: 10, zIndex: 1, paragraphs: [para([run('부제목 텍스트', { fontSize: 40 })])] }),
      titleBox('t', '진짜 제목', 2),
    ]);
    expect(findTitleElement(slide)?.id).toBe('t');
    expect(deriveSlideTitle(slide)).toBe('진짜 제목');
  });

  it('recognises imported placeholder names (Title 1 / 제목 1 / Section Title) and rejects Subtitle 2', () => {
    for (const name of ['Title 1', '제목 1', 'Section Title', '섹션 제목', 'Slide Title']) {
      const slide = slideOf('s', 'x', [bodyBox('b', ['본문 내용입니다'], 1), textBox('t', ['머리말'], { name, zIndex: 2 })]);
      expect(findTitleElement(slide)?.id, name).toBe('t');
    }
    const sub = slideOf('s', 'x', [textBox('t', ['머리말'], { name: 'Subtitle 2', zIndex: 2 })]);
    expect(findTitleElement(sub)).toBeNull();
  });

  it('falls back to the largest heading-sized text box (ties: smaller y), then to the label', () => {
    const big = textBox('big', [para([run('큰 글씨', { fontSize: 40 })])], { y: 200, zIndex: 3 });
    const bigHigher = textBox('big2', [para([run('위쪽 큰 글씨', { fontSize: 40 })])], { y: 20, zIndex: 4 });
    const small = bodyBox('b', ['작은 본문'], 1);
    expect(findTitleElement(slideOf('s', '라벨', [small, big, bigHigher]))?.id).toBe('big2');
    const noHeading = slideOf('s', '내 라벨', [small]);
    expect(deriveSlideTitle(noHeading)).toBe('내 라벨');
  });

  it('ignores placeholder labels and uses the first text line instead', () => {
    expect(isPlaceholderSlideTitle('새 슬라이드')).toBe(true);
    expect(isPlaceholderSlideTitle('Slide 12')).toBe(true);
    expect(isPlaceholderSlideTitle('슬라이드 3')).toBe(true);
    expect(isPlaceholderSlideTitle('시장 현황')).toBe(false);
    const slide = slideOf('s', '슬라이드 2', [bodyBox('b', ['첫 줄 내용\n둘째'], 1, 'none')]);
    expect(deriveSlideTitle(slide)).toBe('첫 줄 내용');
    expect(deriveSlideTitle(slideOf('s', 'New Slide', []))).toBe('New Slide');
    expect(deriveSlideTitle(slideOf('s', '', []))).toBe('');
  });

  it('bodyTextElements excludes the title element and keeps reading (z) order', () => {
    const slide = slideOf('s', 'x', [bodyBox('b2', ['둘'], 5), titleBox('t', '제목', 1), bodyBox('b1', ['하나'], 3)]);
    expect(bodyTextElements(slide).map((e) => e.id)).toEqual(['b1', 'b2']);
  });

  it('readingOrder is stable for equal z-index and does not mutate its input', () => {
    const a = textBox('a', ['a'], { zIndex: 2, y: 50 });
    const b = textBox('b', ['b'], { zIndex: 2, y: 10 });
    const c = textBox('c', ['c'], { zIndex: 1, y: 90 });
    const input = [a, b, c];
    expect(readingOrder(input).map((e) => e.id)).toEqual(['c', 'b', 'a']);
    expect(input.map((e) => e.id)).toEqual(['a', 'b', 'c']);
  });
});

describe('slide-text: string helpers', () => {
  it('cleans controls and zero-width characters, finds the first non-blank line', () => {
    expect(cleanText('a\u0000b​c\u0007d\ne')).toBe('abcd\ne');
    expect(firstLine('\n  \n  안녕   하세요 \n둘째')).toBe('안녕 하세요');
    expect(codePointLength('가😀나')).toBe(3);
  });

  it('splits Korean and English sentences without breaking numbers, versions, abbreviations', () => {
    expect(splitSentences('시장은 성장했다. 다음 분기도 오른다! 정말일까? 그렇다.')).toEqual(['시장은 성장했다.', '다음 분기도 오른다!', '정말일까?', '그렇다.']);
    expect(splitSentences('성장률은 3.5%입니다. v1.2 버전 출시.')).toEqual(['성장률은 3.5%입니다.', 'v1.2 버전 출시.']);
    expect(splitSentences('Dr. Kim met Mr. Lee. They left.')).toEqual(['Dr. Kim met Mr. Lee.', 'They left.']);
    expect(splitSentences('1. 서론. 2. 본론입니다.')).toEqual(['1. 서론.', '2. 본론입니다.']);
    expect(splitSentences('全角の文。続きです！')).toEqual(['全角の文。', '続きです！']);
    expect(splitSentences('He said "stop." Then left.')).toEqual(['He said "stop."', 'Then left.']);
    expect(splitSentences('줄1\r\n줄2\n\n줄3')).toEqual(['줄1', '줄2', '줄3']);
    expect(splitSentences('')).toEqual([]);
    expect(splitSentences('   ')).toEqual([]);
    expect(splitSentences('...')).toEqual(['...']);
  });

  it('splitLongText breaks at clauses, then spaces, then hard (surrogate-safe) and loses nothing', () => {
    const clause = '가'.repeat(30) + ', ' + '나'.repeat(30);
    expect(splitLongText(clause, 40)).toEqual(['가'.repeat(30) + ',', '나'.repeat(30)]);
    expect(splitLongText('short', 40)).toEqual(['short']);
    const spaced = 'word '.repeat(30).trim();
    const parts = splitLongText(spaced, 24);
    expect(parts.every((p) => p.length <= 24)).toBe(true);
    expect(parts.join(' ')).toBe(spaced);
    const emoji = '😀'.repeat(40);
    const hard = splitLongText(emoji, 11);
    expect(hard.every((p) => !/[\ud800-\udbff]$/.test(p) && !/^[\udc00-\udfff]/.test(p))).toBe(true);
    expect(hard.join('')).toBe(emoji);
  });

  it('strips bullet glyphs but only strips numbering on request; keeps negative numbers', () => {
    expect(stripGlyphMarker('• 항목')).toBe('항목');
    expect(stripGlyphMarker('- 항목')).toBe('항목');
    expect(stripGlyphMarker('-5도 하락')).toBe('-5도 하락');
    expect(stripGlyphMarker('1. 항목')).toBe('1. 항목');
    expect(stripListMarker('1. 항목')).toBe('항목');
    expect(stripListMarker('(2) 항목')).toBe('항목');
    expect(stripListMarker('가. 항목')).toBe('항목');
    expect(stripListMarker('▶ 3) 항목')).toBe('항목');
  });
});
