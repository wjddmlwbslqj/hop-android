import { describe, expect, it } from 'vitest';
import { buildDeckDraft, buildDeckDraftFromHeadings, outlineItemsFromHeadings, type OutlineSourceItem } from './deck-from-outline';

const h = (level: number, text: string): OutlineSourceItem => ({ kind: 'heading', level, text });
const p = (text: string, extra: { listed?: boolean; level?: number } = {}): OutlineSourceItem => ({ kind: 'paragraph', text, ...extra });

const KO_DOC: OutlineSourceItem[] = [
  h(1, '2026 사업 계획'),
  p('올해 목표를 설명합니다.'),
  h(2, '시장 현황'),
  p('시장 규모는 3.5조 원입니다. 경쟁사는 5곳이며 상위 3사가 70%를 차지합니다. 해외 시장은 별도로 다룹니다.'),
  h(2, '전략'),
  p('• 신규 고객 확보', { listed: true }),
  p('기존 고객 유지', { listed: true }),
  h(3, '세부 과제'),
  p('채널 다변화'),
  p('가격 정책 개선'),
];

describe('buildDeckDraft', () => {
  it('uses the only H1 as the deck title and builds cover + content slides', () => {
    const d = buildDeckDraft(KO_DOC, { labels: { intro: '소개' }, subtitle: ' 홍길동 ' });
    expect(d.title).toBe('2026 사업 계획');
    expect(d.truncated).toBe(false);
    expect(d.slides.map((s) => [s.kind, s.title])).toEqual([
      ['title', '2026 사업 계획'],
      ['content', '소개'],
      ['content', '시장 현황'],
      ['content', '전략'],
    ]);
    expect(d.slides[0].subtitle).toBe('홍길동');
    expect(d.slides[0].sourceIndex).toBe(0);
  });

  it('splits long paragraphs into sentence bullets and strips list glyphs', () => {
    const d = buildDeckDraft(KO_DOC);
    const market = d.slides.find((s) => s.title === '시장 현황')!;
    expect(market.bullets.map((b) => b.text)).toEqual(['시장 규모는 3.5조 원입니다.', '경쟁사는 5곳이며 상위 3사가 70%를 차지합니다.', '해외 시장은 별도로 다룹니다.']);
    const strategy = d.slides.find((s) => s.title === '전략')!;
    expect(strategy.bullets.map((b) => b.text).slice(0, 2)).toEqual(['신규 고객 확보', '기존 고객 유지']);
  });

  it('turns an H3 into a first-level bullet with level-1 children', () => {
    const strategy = buildDeckDraft(KO_DOC).slides.find((s) => s.title === '전략')!;
    expect(strategy.bullets.slice(2)).toEqual([
      { text: '세부 과제', level: 0 }, { text: '채널 다변화', level: 1 }, { text: '가격 정책 개선', level: 1 },
    ]);
  });

  it('creates section slides for several H1s and drops empty optional content slides', () => {
    const d = buildDeckDraft([h(1, '1부'), h(2, '가'), p('내용'), h(1, '2부'), p('직접 본문'), h(1, '3부')], { title: '문서' });
    expect(d.slides.map((s) => `${s.kind}:${s.title}`)).toEqual(['title:문서', 'section:1부', 'content:가', 'section:2부', 'content:2부', 'section:3부']);
    expect(buildDeckDraft([h(1, '1부'), h(1, '2부')], { sectionSlides: false, title: 'x' }).slides.map((s) => s.kind)).toEqual(['title', 'content', 'content']);
  });

  it('puts text before the first heading on an intro slide', () => {
    const d = buildDeckDraft([p('머리말 문장입니다.'), h(2, '본문')], { labels: { intro: '들어가며' }, title: '제목' });
    expect(d.slides[1]).toMatchObject({ title: '들어가며', bullets: [{ text: '머리말 문장입니다.', level: 0 }] });
  });

  it('continues overflowing slides with the same title and a custom label', () => {
    const items = [h(2, '긴 목록'), ...Array.from({ length: 8 }, (_v, i) => p(`항목 ${i + 1}`, { listed: true }))];
    const d = buildDeckDraft(items, { coverSlide: false, maxBullets: 3 });
    expect(d.slides.map((s) => [s.title, s.bullets.length])).toEqual([['긴 목록', 3], ['긴 목록 (2)', 3], ['긴 목록 (3)', 2]]);
    const custom = buildDeckDraft(items, { coverSlide: false, maxBullets: 5, labels: { continued: (t, n) => `${t} - 계속 ${n}` } });
    expect(custom.slides[1].title).toBe('긴 목록 - 계속 2');
  });

  it('cuts over-long sentences to maxBulletChars', () => {
    const long = '가나다라마바사 '.repeat(60).trim();
    const d = buildDeckDraft([h(2, 't'), p(long)], { coverSlide: false, maxBulletChars: 50, maxBullets: 12 });
    expect(d.slides[0].bullets.length).toBeGreaterThan(5);
    expect(d.slides[0].bullets.every((b) => b.text.length <= 50)).toBe(true);
    expect(d.slides[0].bullets.map((b) => b.text).join(' ')).toBe(long);
  });

  it('honours maxSlides and reports truncation', () => {
    const d = buildDeckDraft(Array.from({ length: 30 }, (_v, i) => h(2, `슬라이드 ${i}`)), { maxSlides: 5, coverSlide: false });
    expect(d.slides).toHaveLength(5);
    expect(d.truncated).toBe(true);
  });

  it('can copy body paragraphs into speaker notes', () => {
    const d = buildDeckDraft([h(2, 'a'), p('첫 문장입니다. 둘째 문장입니다.'), p('셋째')], { coverSlide: false, notesFromBody: true });
    expect(d.slides[0].notes).toBe('첫 문장입니다. 둘째 문장입니다.\n셋째');
    expect(buildDeckDraft([h(2, 'a'), p('x')], { coverSlide: false }).slides[0].notes).toBe('');
  });

  it('keeps an explicit title and treats the lone H1 as a section', () => {
    const d = buildDeckDraft([h(1, '장'), p('본문')], { title: '직접 지정' });
    expect(d.title).toBe('직접 지정');
    expect(d.slides.map((s) => s.kind)).toEqual(['title', 'section', 'content']);
  });

  it('survives hostile input without throwing or leaking control characters', () => {
    const items: OutlineSourceItem[] = [
      h(Number.NaN, '\u0000​'), h(-4, '  '), h(99, 'deep\u0007'), p(''), p('   \n  '), p('__proto__'), p('a\u0000b​c', { level: Number.NaN }),
      h(0, 'zero'), p('x'.repeat(5000)),
    ];
    const d = buildDeckDraft(items, { maxBulletChars: Number.NaN, maxBullets: -3, maxSlides: Number.POSITIVE_INFINITY });
    const all = JSON.stringify(d);
    expect(all).not.toMatch(/[\u0000\u0007​]/);
    expect(d.slides.every((s) => s.bullets.length <= 1)).toBe(true);
    expect(d.slides.flatMap((s) => s.bullets).every((b) => b.text.length <= 110)).toBe(true);
  });

  it('handles empty input and a very large outline quickly', () => {
    expect(buildDeckDraft([])).toEqual({ title: '', slides: [], truncated: false });
    const big: OutlineSourceItem[] = [];
    for (let i = 0; i < 20000; i += 1) big.push(i % 5 === 0 ? h(2, `장 ${i}`) : p(`문장 ${i}입니다.`));
    const started = Date.now();
    const d = buildDeckDraft(big, { maxSlides: 300 });
    expect(Date.now() - started).toBeLessThan(2000);
    expect(d.slides.length).toBeLessThanOrEqual(300);
    expect(d.truncated).toBe(true);
  });
});

describe('headings + paragraphs adapter', () => {
  const headings = [{ level: 1, text: '문서' }, { level: 2, text: '가', index: 10 }, { level: 2, text: '나', index: 20 }];

  it('interleaves paragraphs under their heading and puts unowned text first', () => {
    const items = outlineItemsFromHeadings(headings, [
      { text: '머리말' }, { text: '가의 내용', headingIndex: 1 }, { text: '나의 내용', headingIndex: 2 }, { text: '가의 둘째', headingIndex: 1 },
      { text: '범위 밖', headingIndex: 9 }, { text: '음수', headingIndex: -1 }, { text: '소수', headingIndex: 1.5 },
    ]);
    expect(items.map((i) => (i.kind === 'heading' ? `H${i.level}:${i.text}` : i.text))).toEqual([
      '머리말', '범위 밖', '음수', '소수', 'H1:문서', 'H2:가', '가의 내용', '가의 둘째', 'H2:나', '나의 내용',
    ]);
  });

  it('orders headings by their document index and ignores array order', () => {
    const items = outlineItemsFromHeadings(
      [{ level: 2, text: '둘째', index: 5 }, { level: 2, text: '첫째', index: 1 }],
      [{ text: 'a', headingIndex: 0 }, { text: 'b', headingIndex: 1 }],
    );
    expect(items.map((i) => (i.kind === 'heading' ? i.text : i.text))).toEqual(['첫째', 'b', '둘째', 'a']);
  });

  it('builds the same draft as the flat item list', () => {
    const viaAdapter = buildDeckDraftFromHeadings(
      [{ level: 1, text: '2026 사업 계획' }, { level: 2, text: '시장 현황' }],
      [{ text: '시장 규모는 3.5조 원입니다. 경쟁사는 5곳입니다.', headingIndex: 1 }],
      { coverSlide: true },
    );
    expect(viaAdapter.slides.map((s) => [s.kind, s.title, s.bullets.length])).toEqual([['title', '2026 사업 계획', 0], ['content', '시장 현황', 2]]);
    expect(buildDeckDraftFromHeadings([], [])).toEqual({ title: '', slides: [], truncated: false });
  });
});
