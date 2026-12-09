import { describe, expect, it } from 'vitest';
import { bodyBox, chartEl, deckOf, sampleDeck, slideOf, tableEl, titleBox } from '../test-support/deck-fixtures';
import { buildStatsViewModel, createCountFormatter, type StatsTranslate } from './slide-stats-view';
import { computeDeckStats } from './slide-stats';

const tr: StatsTranslate = (key, params) => (params ? `${key}|${Object.entries(params).map(([k, v]) => `${k}=${v}`).join(',')}` : key);

describe('buildStatsViewModel', () => {
  it('shows exactly the numbers of computeDeckStats', () => {
    const deck = sampleDeck();
    const stats = computeDeckStats(deck);
    const vm = buildStatsViewModel(stats, tr, 'en');
    const overview = Object.fromEntries(vm.overview.map((r) => [r.key, r.value]));
    expect(overview.slides).toBe(String(stats.slides));
    expect(overview.talkTime).toBe(stats.estimatedTalkLabel);
    expect(overview.withoutTitle).toBe(String(stats.slidesWithoutTitle));
    expect(overview.withoutNotes).toBe(String(stats.slides - stats.slidesWithNotes));
    expect(overview.tableCells).toBe(String(stats.tableCells));
    const objects = Object.fromEntries(vm.objects.map((r) => [r.key, r.value]));
    expect(objects).toEqual({
      total: String(stats.objects.total), text: String(stats.objects.text), shape: String(stats.objects.shape),
      image: String(stats.objects.image), table: String(stats.objects.table), chart: String(stats.objects.chart),
    });
    const title = vm.text.find((r) => r.key === 'title');
    expect(title).toMatchObject({ words: String(stats.titleCounts.words), chars: String(stats.titleCounts.chars), charsNoSpaces: String(stats.titleCounts.charsNoSpaces) });
    expect(vm.slides).toHaveLength(deck.slides.length);
    expect(vm.slides.map((s) => s.talk)).toEqual(stats.perSlide.map((s) => `${String(Math.floor(s.estimatedTalkSeconds / 60)).padStart(2, '0')}:${String(s.estimatedTalkSeconds % 60).padStart(2, '0')}`));
  });

  it('totals the three text groups', () => {
    const stats = computeDeckStats(sampleDeck());
    const vm = buildStatsViewModel(stats, tr, 'en');
    const total = vm.text.find((r) => r.key === 'total');
    expect(total?.words).toBe(String(stats.titleCounts.words + stats.bodyCounts.words + stats.notesCounts.words));
    expect(total?.chars).toBe(String(stats.titleChars + stats.bodyChars + stats.notesChars));
  });

  it('flags untitled, empty and note-less slides with text labels', () => {
    const deck = deckOf([
      slideOf('a', '', []),
      slideOf('b', 'Intro', [titleBox('tb', 'Intro'), bodyBox('bb', ['one two'])], 'spoken'),
      slideOf('c', 'Data', [titleBox('tc', 'Data'), tableEl('tt', [['x', 'y'], ['1', '2']]), chartEl('cc')]),
    ]);
    const vm = buildStatsViewModel(computeDeckStats(deck), tr, 'en');
    const [a, b, c] = vm.slides;
    expect(a.flags).toEqual(['empty', 'noTitle', 'noNotes']);
    expect(a.untitled).toBe(true);
    expect(a.title).toBe('hop.slideStats.untitled');
    expect(a.flagLabels).toEqual(['hop.slideStats.flagEmpty', 'hop.slideStats.flagNoTitle', 'hop.slideStats.flagNoNotes']);
    expect(b.flags).toEqual([]);
    expect(c.flags).toEqual(['noNotes']);
    expect(c.objects).toBe('3');
  });

  it('survives an empty deck and huge numbers without throwing', () => {
    const stats = computeDeckStats(deckOf([]));
    const vm = buildStatsViewModel(stats, tr, 'ko');
    expect(vm.slides).toEqual([]);
    expect(vm.overview[0].value).toBe('0');
    expect(vm.summary).toContain('count=0');
    const big = { ...stats, slides: 1234567, tableCells: 98765432 };
    const bigVm = buildStatsViewModel(big, tr, 'en');
    expect(bigVm.overview[0].value).toBe('1,234,567');
    expect(bigVm.overview.find((r) => r.key === 'tableCells')?.value).toBe('98,765,432');
  });

  it('formats with the UI locale and falls back for a broken locale tag', () => {
    expect(createCountFormatter('en')(1234.5)).toBe('1,234.5');
    expect(createCountFormatter('not a locale!!')(1234)).toBe('1,234');
    expect(createCountFormatter('en')(Number.NaN)).toBe('0');
  });

  it('puts count and time in the status summary', () => {
    const stats = computeDeckStats(sampleDeck());
    const vm = buildStatsViewModel(stats, tr, 'en');
    expect(vm.summary).toBe(`hop.slideStats.statusSummary|count=3,time=${stats.estimatedTalkLabel}`);
  });

  it('jr-17: one slide uses the singular summary key', () => {
    const stats = { ...computeDeckStats(sampleDeck()), slides: 1 };
    expect(buildStatsViewModel(stats, tr, 'en').summary).toMatch(/^hop\.slideStats\.statusSummary\.one\|count=1,/);
  });
});
