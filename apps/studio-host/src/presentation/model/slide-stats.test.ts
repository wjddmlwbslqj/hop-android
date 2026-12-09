import { describe, expect, it } from 'vitest';
import { formatPresenterElapsed } from '../../host/deckcraft/slideshow';
import {
  computeDeckStats, computeSlideStats, countText, estimateTalkSeconds, estimateTalkSecondsRaw, formatMmSs,
} from './slide-stats';
import { bodyBox, deckOf, sampleDeck, slideOf, tableEl, titleBox } from '../test-support/deck-fixtures';

describe('countText', () => {
  it('counts code points, non-space chars and whitespace tokens (Korean eojeol)', () => {
    expect(countText('')).toEqual({ chars: 0, charsNoSpaces: 0, words: 0 });
    expect(countText('안녕 하세요')).toEqual({ chars: 6, charsNoSpaces: 5, words: 2 });
    expect(countText('  a\tb\nc  ')).toEqual({ chars: 9, charsNoSpaces: 3, words: 3 });
    expect(countText('😀 가')).toEqual({ chars: 3, charsNoSpaces: 2, words: 2 });
    expect(countText('a\u0000b​c')).toEqual({ chars: 3, charsNoSpaces: 3, words: 1 });
  });
});

describe('talk time model', () => {
  it('times Korean per character and Latin per word', () => {
    expect(estimateTalkSecondsRaw('가'.repeat(300))).toBeCloseTo(60, 5);
    expect(estimateTalkSecondsRaw('word '.repeat(130))).toBeCloseTo(60, 5);
    expect(estimateTalkSecondsRaw('가'.repeat(150) + ' ' + 'word '.repeat(65))).toBeCloseTo(60, 5);
    expect(estimateTalkSeconds('가'.repeat(301))).toBe(61);
    expect(estimateTalkSeconds('')).toBe(0);
    expect(estimateTalkSeconds('... --- !!!')).toBe(0);
  });

  it('honours custom rates and ignores nonsense rates', () => {
    expect(estimateTalkSecondsRaw('가'.repeat(100), { charsPerMinute: 100 })).toBeCloseTo(60, 5);
    expect(Number.isFinite(estimateTalkSecondsRaw('가나다', { charsPerMinute: 0 }))).toBe(true);
  });

  it('formats mm:ss exactly like the presenter timer', () => {
    for (const s of [0, 5, 59, 60, 125, 3599, 3600, 6001]) expect(formatMmSs(s)).toBe(formatPresenterElapsed(s));
    expect(formatMmSs(-4)).toBe('00:00');
    expect(formatMmSs(Number.NaN)).toBe('00:00');
    expect(formatMmSs(61.6)).toBe('01:02');
  });
});

describe('computeDeckStats', () => {
  it('counts slides, objects by kind, text groups and table cells', () => {
    const stats = computeDeckStats(sampleDeck());
    expect(stats.slides).toBe(3);
    expect(stats.objects).toMatchObject({ total: 8, text: 5, shape: 1, table: 1, chart: 1, image: 0 });
    expect(stats.tableCells).toBe(6);
    expect(stats.slidesWithNotes).toBe(2);
    expect(stats.slidesWithoutTitle).toBe(0);
    expect(stats.titleCounts.chars).toBe('2026 사업 계획'.length + '시장 현황'.length + '성과 요약'.length);
    expect(stats.titleChars).toBe(stats.titleCounts.chars);
    expect(stats.notesChars).toBe(stats.notesCounts.chars);
    expect(stats.bodyChars).toBeGreaterThan(50);
    expect(stats.perSlide).toHaveLength(3);
    expect(stats.estimatedTalkLabel).toBe(formatMmSs(stats.estimatedTalkSeconds));
  });

  it('times a slide from its notes when present, from title + body otherwise, plus visuals', () => {
    const noNotes = slideOf('a', 'x', [titleBox('t', '가'.repeat(30)), bodyBox('b', ['나'.repeat(270)])]);
    expect(computeSlideStats(noNotes).estimatedTalkSeconds).toBe(60);
    const withNotes = { ...noNotes, notes: '다'.repeat(150) };
    expect(computeSlideStats(withNotes).estimatedTalkSeconds).toBe(30);
    const withTable = slideOf('a', 'x', [titleBox('t', '가'.repeat(30)), tableEl('tb', [['a', 'b']])]);
    expect(computeSlideStats(withTable).estimatedTalkSeconds).toBe(6 + 4);
  });

  it('enforces the minimum per content slide and gives an empty slide 0', () => {
    expect(computeSlideStats(slideOf('a', 'x', [titleBox('t', '짧음')])).estimatedTalkSeconds).toBe(5);
    expect(computeSlideStats(slideOf('a', '', [])).estimatedTalkSeconds).toBe(0);
    expect(computeSlideStats(slideOf('a', '', []), { minSecondsPerSlide: 9 }).estimatedTalkSeconds).toBe(0);
    expect(computeSlideStats(slideOf('a', 'x', [titleBox('t', '짧음')]), { minSecondsPerSlide: 9 }).estimatedTalkSeconds).toBe(9);
  });

  it('handles an empty deck and decks of empty slides', () => {
    const empty = computeDeckStats(deckOf([]));
    expect(empty).toMatchObject({ slides: 0, estimatedTalkSeconds: 0, estimatedTalkLabel: '00:00', bodyChars: 0 });
    const blank = computeDeckStats(deckOf([slideOf('a', '', [])]));
    expect(blank.slidesWithoutTitle).toBe(1);
    expect(blank.estimatedTalkSeconds).toBe(0);
  });

  it('counts titles via the title element, not the body', () => {
    const slide = slideOf('a', 'x', [titleBox('t', '제목 글자'), bodyBox('b', ['본문 하나', '본문 둘'])]);
    const s = computeSlideStats(slide);
    expect(s.titleCounts.chars).toBe(5);
    expect(s.bodyCounts.words).toBe(4);
    expect(s.title).toBe('제목 글자');
  });
});
