import { describe, expect, it } from 'vitest';
import hopEn from '../../hop-i18n/locales/en';
import hopKo from '../../hop-i18n/locales/ko';
import { t } from '../../hop-i18n';
import type { DeckNotice } from './doc-to-deck-model';
import { docToDeckLabels, handOverText, headingStatsText, noticeText, slideKindText } from './doc-to-deck-labels';
import { handOverMessageKey } from './doc-to-deck-send';
import { docToDeckCommand } from './doc-to-deck-command';

const PREFIX = 'hop.docToDeck.';

describe('hop.docToDeck catalog', () => {
  it('has the same keys and placeholders in Korean and English', () => {
    const ko = Object.keys(hopKo).filter((k) => k.startsWith(PREFIX)).sort();
    const en = Object.keys(hopEn).filter((k) => k.startsWith(PREFIX)).sort();
    expect(ko.length).toBeGreaterThan(40);
    expect(en).toEqual(ko);
    const placeholders = (text: string) => [...text.matchAll(/\{(\w+)\}/g)].map((m) => m[1]).sort();
    for (const key of ko) {
      expect(placeholders((hopEn as Record<string, string>)[key]), key).toEqual(placeholders((hopKo as Record<string, string>)[key]));
    }
  });

  it('never names an external product', () => {
    const banned = /wordcraft|deckcraft|gridcraft|showcraft|데크크래프트/i;
    for (const [key, value] of Object.entries({ ...hopKo, ...hopEn })) {
      if (key.startsWith(PREFIX)) expect(value, key).not.toMatch(banned);
    }
  });

  it('every notice, kind and hand-over outcome resolves to real text', () => {
    const notices: DeckNotice[] = [
      { code: 'no-headings', severity: 'info' },
      { code: 'level3-promoted', severity: 'info' },
      { code: 'capped-paragraphs', severity: 'warn', scanned: 20000, total: 91234 },
      { code: 'capped-chars', severity: 'warn' },
      { code: 'capped-paragraph-text', severity: 'warn' },
      { code: 'truncated-slides', severity: 'warn', max: 200 },
    ];
    for (const notice of notices) {
      const text = noticeText(notice);
      expect(text, notice.code).not.toContain('hop.docToDeck');
      expect(text, notice.code).not.toMatch(/\{\w+\}/);
    }
    expect(noticeText(notices[2])).toContain('20000');
    for (const kind of ['title', 'section', 'content'] as const) expect(slideKindText(kind)).not.toContain('hop.docToDeck');
    expect(headingStatsText({ h1: 1, h2: 2, h3: 3, paragraphs: 4 })).not.toMatch(/\{\w+\}/);
    expect(handOverText({ ok: true, slideCount: 7 })).toContain('7');
    for (const reason of ['no-receiver', 'rejected', 'receiver-error', 'empty'] as const) {
      const key = handOverMessageKey({ ok: false, reason });
      expect(t(key), key).not.toBe(key);
    }
    const labels = docToDeckLabels();
    expect(labels.chunkTitle(3)).toContain('3');
    expect(labels.intro).not.toBe('hop.docToDeck.introSlide');
  });

  it('labels the command', () => {
    expect(docToDeckCommand.id).toBe('tools:doc-to-deck');
    expect(docToDeckCommand.label).not.toBe('hop.docToDeck.command');
  });
});
