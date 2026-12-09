import { describe, expect, it } from 'vitest';
import { REGISTERED_FONTS } from '../../core/font-catalog';
import { isAuthoringBlockedFontFamily } from '../../core/font-authoring-policy';
import { para, run, slideOf, textBox } from '../test-support/deck-fixtures';
import { createBlankDeck, createTextElement } from './slide-model';
import {
  buildFontGroups,
  collectDeckFontFamilies,
  customFontOption,
  filterFontGroups,
  normalizeFontKey,
  RECOMMENDED_FONTS,
  resolveFontValue,
  THEME_BODY_VALUE,
  THEME_HEADING_VALUE,
} from './slide-fonts';

const theme = { headingFont: '맑은 고딕', bodyFont: 'Pretendard' };
const groups = (extra: Partial<Parameters<typeof buildFontGroups>[0]> = {}) =>
  buildFontGroups({ theme, deckFamilies: [], registered: REGISTERED_FONTS, ...extra });

describe('buildFontGroups', () => {
  it('orders the groups and offers the theme heading / body options first', () => {
    const g = groups({ deckFamilies: ['Calibri'] });
    expect(g.map((x) => x.id)).toEqual(['theme', 'deck', 'recommended', 'all']);
    expect(g[0].options).toEqual([
      { value: THEME_HEADING_VALUE, family: '맑은 고딕', theme: 'heading' },
      { value: THEME_BODY_VALUE, family: 'Pretendard', theme: 'body' },
    ]);
    expect(g[1].options.map((o) => o.family)).toEqual(['Calibri']);
  });

  it('lists a family once across groups (deck > recommended > all) and never a blocked one', () => {
    const g = groups({ deckFamilies: ['나눔고딕', 'HY헤드라인M', '휴먼명조'] });
    const seen = new Set<string>();
    for (const group of g.filter((x) => x.id !== 'theme')) {
      for (const o of group.options) {
        const key = normalizeFontKey(o.family);
        expect(seen.has(key)).toBe(false);
        seen.add(key);
        expect(isAuthoringBlockedFontFamily(o.family)).toBe(false);
      }
    }
    expect(g.find((x) => x.id === 'recommended')!.options.some((o) => o.family === '나눔고딕')).toBe(false);
    expect(g.find((x) => x.id === 'deck')!.options.map((o) => o.family)).toEqual(['나눔고딕']);
  });

  it('recommended only holds fonts the app can show; detected system fonts join "all"', () => {
    const none = buildFontGroups({ theme, deckFamilies: [], registered: [] });
    const rec = none.find((x) => x.id === 'recommended')!.options.map((o) => o.family);
    expect(rec).toContain('Arial');
    expect(rec).not.toContain('Pretendard');
    const withSystem = buildFontGroups({ theme, deckFamilies: [], registered: [], detected: ['Apple SD Gothic Neo'] });
    expect(withSystem.find((x) => x.id === 'all')!.options.map((o) => o.family)).toContain('Apple SD Gothic Neo');
  });

  it('drops empty groups and tolerates junk names', () => {
    const g = buildFontGroups({ theme: { headingFont: '', bodyFont: '' }, deckFamilies: ['', '   ', 'A  B'], registered: [''] });
    expect(g.find((x) => x.id === 'theme')).toBeUndefined();
    expect(g.find((x) => x.id === 'deck')!.options[0].family).toBe('A B');
    expect(RECOMMENDED_FONTS.length).toBeGreaterThan(10);
  });
});

describe('filterFontGroups', () => {
  const all = groups();
  it('matches case-, space- and width-insensitively on every word', () => {
    const hit = filterFontGroups(all, 'noto sans');
    const names = hit.flatMap((g) => g.options.map((o) => o.family));
    expect(names).toContain('Noto Sans KR');
    expect(names.every((n) => normalizeFontKey(n).includes('noto') && normalizeFontKey(n).includes('sans'))).toBe(true);
    expect(filterFontGroups(all, 'NOTOSANSKR').flatMap((g) => g.options.map((o) => o.family))).toContain('Noto Sans KR');
    expect(filterFontGroups(all, 'ＰＲＥＴＥＮＤＡＲＤ').flatMap((g) => g.options.map((o) => o.family))).toContain('Pretendard');
  });

  it('finds Korean names and returns everything for an empty query', () => {
    expect(filterFontGroups(all, '나눔').flatMap((g) => g.options.map((o) => o.family)).every((n) => n.includes('나눔'))).toBe(true);
    expect(filterFontGroups(all, '   ')).toEqual(all);
    expect(filterFontGroups(all, 'zzzz-not-a-font')).toEqual([]);
  });

  it('does not mutate its input', () => {
    const before = JSON.stringify(all);
    filterFontGroups(all, 'a');
    expect(JSON.stringify(all)).toBe(before);
  });
});

describe('customFontOption / resolveFontValue', () => {
  const all = groups();
  it('offers a typed unknown name once and nothing for existing ones', () => {
    expect(customFontOption('My Corporate Sans', all)).toEqual({ value: 'My Corporate Sans', family: 'My Corporate Sans' });
    expect(customFontOption('pretendard', all)).toBeNull();
    expect(customFontOption('   ', all)).toBeNull();
    expect(customFontOption('x'.repeat(200), all)).toBeNull();
  });

  it('rejects markup / separators and maps blocked names to the policy fallback', () => {
    expect(customFontOption('Arial"; color: red', all)).toBeNull();
    expect(customFontOption('<b>x</b>', all)).toBeNull();
    expect(customFontOption('a\u0000b', all)).toBeNull();
    const blocked = customFontOption('HY견고딕', all);
    expect(blocked === null || !isAuthoringBlockedFontFamily(blocked.family)).toBe(true);
  });

  it('resolves theme values to the theme fonts and sanitizes plain values', () => {
    expect(resolveFontValue(THEME_HEADING_VALUE, theme)).toBe('맑은 고딕');
    expect(resolveFontValue(THEME_BODY_VALUE, theme)).toBe('Pretendard');
    expect(resolveFontValue('  Arial ', theme)).toBe('Arial');
    expect(isAuthoringBlockedFontFamily(resolveFontValue('휴먼명조', theme))).toBe(false);
  });
});

describe('collectDeckFontFamilies', () => {
  it('collects run families of text boxes and shapes in first-use order', () => {
    const deck = createBlankDeck('en');
    deck.slides = [
      slideOf('s1', 'A', [textBox('a', ['x']), createTextElement({ id: 'b', paragraphs: [para([run('y', { fontFamily: 'Calibri' }), run('z', { fontFamily: '  ' })])] })]),
      slideOf('s2', 'B', [createTextElement({ id: 'c', paragraphs: [para([run('w', { fontFamily: '바탕' }), run('v', { fontFamily: 'Calibri' })])] })]),
    ];
    expect(collectDeckFontFamilies(deck)).toEqual(['맑은 고딕', 'Calibri', '바탕']);
  });
});
