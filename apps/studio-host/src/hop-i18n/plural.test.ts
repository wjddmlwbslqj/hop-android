import { afterEach, describe, expect, it } from 'vitest';
import { setLocale } from '@/upstream/i18n';
import hopEn from './locales/en';
import hopKo from './locales/ko';
import { t } from './index';
import { pluralKey, tCount } from './plural';

describe('plural keys (cq-04)', () => {
  afterEach(() => setLocale('ko'));

  it('selects the .one variant only for an English singular', () => {
    expect(pluralKey('hop.x.count', 1, 'en')).toBe('hop.x.count.one');
    expect(pluralKey('hop.x.count', 0, 'en')).toBe('hop.x.count');
    expect(pluralKey('hop.x.count', 2, 'en')).toBe('hop.x.count');
    expect(pluralKey('hop.x.count', 1, 'ko')).toBe('hop.x.count');
  });

  it('every .one key has its base key, and ko keeps the base text', () => {
    for (const key of Object.keys(hopEn).filter((k) => k.endsWith('.one'))) {
      const base = key.slice(0, -'.one'.length);
      expect(hopEn[base as keyof typeof hopEn], base).toBeDefined();
      expect(hopKo[key as keyof typeof hopKo], key).toBe(hopKo[base as keyof typeof hopKo]);
    }
  });

  it('renders English singular and plural counts without "(s)" or "1 ...s"', () => {
    setLocale('en');
    expect(t(pluralKey('hop.slideFind.counterIdle', 1), { total: 1 })).toBe('1 match');
    expect(t(pluralKey('hop.slideFind.counterIdle', 3), { total: 3 })).toBe('3 matches');
    expect(tCount('hop.slideStats.statusSummary', 1, { time: '0:30' })).toBe('1 slide · ~0:30');
    expect(tCount('hop.slidePrint.perPageOption', 2)).toBe('2 slides per page');
    for (const [key, value] of Object.entries(hopEn)) {
      if (key.startsWith('hop.')) expect(value, key).not.toMatch(/\(s\)/);
    }
  });

  it('leaves Korean unchanged', () => {
    setLocale('ko');
    expect(tCount('hop.slideStats.statusSummary', 1, { time: '0:30' })).toBe(t('hop.slideStats.statusSummary', { count: 1, time: '0:30' }));
  });
});
