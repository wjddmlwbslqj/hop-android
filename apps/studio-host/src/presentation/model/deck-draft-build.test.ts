import { describe, expect, it } from 'vitest';
import { buildDeckDraft, type DeckDraft, type OutlineSourceItem } from './deck-from-outline';
import { deckDraftToDeck, estimateLineCount, fitFontSize } from './deck-draft-build';
import { createSlideFromLayout, type SlideLayoutKind, type TextElement } from './slide-model';
import { slideToContent } from './slide-content';
import { findTitleElement } from './slide-text';
import { SLIDE_THEMES, getSlideTheme } from './themes';

const FIRST_NAMES = /^(제목|섹션 제목|Title|Section Title)$/;
const SECOND_NAMES: Record<string, RegExp> = { title: /^(부제목|Subtitle)$/, section: /^(요약|Summary)$/, 'title-content': /^(본문|Body)$/ };

describe('factory-order contract', () => {
  for (const layout of ['title', 'section', 'title-content'] as SlideLayoutKind[]) {
    for (const lang of ['ko', 'en'] as const) {
      it(`${layout}/${lang}: text elements are [title, secondary] in that order`, () => {
        for (const theme of SLIDE_THEMES) {
          const slide = createSlideFromLayout(layout, theme, lang, 960, 540);
          const texts = slide.elements.filter((e): e is TextElement => e.kind === 'text');
          expect(texts).toHaveLength(2);
          expect(texts[0].name).toMatch(FIRST_NAMES);
          expect(texts[1].name).toMatch(SECOND_NAMES[layout]);
          expect(findTitleElement(slide)?.id).toBe(texts[0].id);
          expect(texts[0].y).toBeLessThan(texts[1].y);
        }
      });
    }
  }
  it('the blank layout has no text elements to fill', () => {
    expect(createSlideFromLayout('blank', getSlideTheme('clean'), 'ko').elements.filter((e) => e.kind === 'text')).toHaveLength(0);
  });
});

const items: OutlineSourceItem[] = [
  { kind: 'heading', level: 1, text: '2026 사업 계획' },
  { kind: 'heading', level: 2, text: '시장 현황' },
  { kind: 'paragraph', text: '시장 규모는 3.5조 원입니다. 경쟁사는 5곳입니다.' },
  { kind: 'heading', level: 3, text: '세부' },
  { kind: 'paragraph', text: '채널 다변화' },
  { kind: 'heading', level: 2, text: '제목만 있는 슬라이드' },
];

describe('deckDraftToDeck', () => {
  const draft = buildDeckDraft(items, { subtitle: '홍길동 · 2026.01', notesFromBody: true });

  it('creates cover + content slides filled from the draft, with no placeholder text left', () => {
    const deck = deckDraftToDeck(draft, { lang: 'ko', themeId: 'executive' });
    expect(deck.title).toBe('2026 사업 계획.pptx');
    expect(deck.themeId).toBe('executive');
    expect(deck.slides.map((s) => s.layout)).toEqual(['title', 'title-content', 'title-content']);
    const cover = slideToContent(deck.slides[0]);
    expect(cover.headline).toBe('2026 사업 계획');
    expect(cover.blocks.map((b) => (b as { text?: string }).text)).toEqual(['홍길동 · 2026.01']);
    const content = slideToContent(deck.slides[1]);
    expect(content.headline).toBe('시장 현황');
    expect(content.blocks.map((b) => (b as { text: string; level: number }).text)).toEqual(['시장 규모는 3.5조 원입니다.', '경쟁사는 5곳입니다.', '세부', '채널 다변화']);
    expect(content.blocks.map((b) => (b as { level: number }).level)).toEqual([0, 0, 0, 1]);
    expect(deck.slides[1].notes).toContain('시장 규모는 3.5조 원입니다.');
    expect(deck.slides[1].title).toBe('시장 현황');
  });

  it('drops empty subtitle and body elements instead of leaving sample text', () => {
    const deck = deckDraftToDeck(draft, { lang: 'en' });
    const titleOnly = deck.slides[2];
    expect(titleOnly.elements.filter((e) => e.kind === 'text')).toHaveLength(1);
    const bare = deckDraftToDeck(buildDeckDraft([], { title: 'Only title' }), { lang: 'en' });
    expect(bare.slides).toHaveLength(1);
    expect(bare.slides[0].elements.filter((e) => e.kind === 'text')).toHaveLength(1);
    const section = deckDraftToDeck({ title: '', truncated: false, slides: [{ kind: 'section', title: '가', subtitle: '', bullets: [], notes: '', sourceIndex: 1 }] }, { lang: 'ko' });
    expect(section.slides[0].layout).toBe('section');
    expect(section.slides[0].elements.filter((e) => e.kind === 'text')).toHaveLength(1);
  });

  it('writes list levels and shrinks the font of crowded slides', () => {
    const crowded: DeckDraft = {
      title: 't', truncated: false,
      slides: [{ kind: 'content', title: '많은 내용', subtitle: '', notes: '', sourceIndex: 0,
        bullets: Array.from({ length: 6 }, (_v, i) => ({ text: `${'가나다라마바사아자차'.repeat(11)}`.slice(0, 110), level: (i % 2) as 0 | 1 })) }],
    };
    const deck = deckDraftToDeck(crowded, { lang: 'ko' });
    const body = deck.slides[0].elements.find((e) => e.kind === 'text' && e.name.match(/본문/)) as TextElement;
    expect(body.paragraphs.map((p) => p.level ?? 0)).toEqual([0, 1, 0, 1, 0, 1]);
    expect(body.paragraphs.every((p) => p.bullet === 'bullet')).toBe(true);
    const size = body.paragraphs[0].runs[0].fontSize!;
    expect(size).toBeLessThan(20);
    expect(size).toBeGreaterThanOrEqual(12);
    const calm = deckDraftToDeck({ ...crowded, slides: [{ ...crowded.slides[0], bullets: [{ text: '짧은 항목', level: 0 }] }] }, { lang: 'ko' });
    expect((calm.slides[0].elements.find((e) => e.kind === 'text' && e.name === '본문') as TextElement).paragraphs[0].runs[0].fontSize).toBe(20);
  });

  it('keeps the title on one line where possible and never goes below the minimum', () => {
    const long = '아주 긴 제목입니다 '.repeat(20).trim();
    const deck = deckDraftToDeck({ title: long, truncated: false, slides: [{ kind: 'content', title: long, subtitle: '', bullets: [{ text: 'x', level: 0 }], notes: '', sourceIndex: 0 }] }, { lang: 'ko' });
    const title = deck.slides[0].elements.find((e) => e.kind === 'text' && e.name === '제목') as TextElement;
    expect(title.paragraphs[0].runs[0].fontSize).toBe(18);
    const short = deckDraftToDeck({ title: 'a', truncated: false, slides: [{ kind: 'content', title: '짧음', subtitle: '', bullets: [], notes: '', sourceIndex: 0 }] }, { lang: 'ko' });
    expect((short.slides[0].elements.find((e) => e.kind === 'text') as TextElement).paragraphs[0].runs[0].fontSize).toBe(28);
  });

  it('applies the 4:3 aspect ratio to the deck and the generated slides', () => {
    const deck = deckDraftToDeck(draft, { lang: 'ko', aspectRatio: '4:3' });
    expect([deck.aspectRatio, deck.slideWidthPt, deck.slideHeightPt]).toEqual(['4:3', 720, 540]);
    const titleEl = deck.slides[1].elements.find((e) => e.kind === 'text') as TextElement;
    expect(titleEl.x + titleEl.w).toBeLessThanOrEqual(720);
  });

  it('keeps the factory starter slide for an empty draft', () => {
    const deck = deckDraftToDeck({ title: '', slides: [], truncated: false }, { lang: 'en' });
    expect(deck.slides).toHaveLength(1);
    expect(deck.title).toBe('Presentation.pptx');
  });

  it('builds safe file names', () => {
    const named = (title: string) => deckDraftToDeck({ title, slides: [], truncated: false }, { lang: 'ko' }).title;
    expect(named('a/b:c*d?')).toBe('a_b_c_d_.pptx');
    expect(named('..')).toBe('새 프레젠테이션.pptx');
    expect(named('   ')).toBe('새 프레젠테이션.pptx');
    expect(new TextEncoder().encode(named('가'.repeat(200))).length).toBeLessThanOrEqual(255);
    expect(deckDraftToDeck({ title: 'x', slides: [], truncated: false }, { lang: 'ko', fileName: '내 파일.pptx' }).title).toBe('내 파일.pptx');
  });
});

describe('font fitting', () => {
  const box = { w: 816, h: 372 };

  it('counts CJK characters as full-width and Latin as narrower', () => {
    expect(estimateLineCount('가'.repeat(38), 20, 800)).toBe(1);
    expect(estimateLineCount('가'.repeat(42), 20, 800)).toBe(2);
    expect(estimateLineCount('a'.repeat(60), 20, 800)).toBe(1);
    expect(estimateLineCount('a'.repeat(120), 20, 800)).toBe(2);
    expect(estimateLineCount('', 20, 800)).toBe(1);
  });

  it('returns the maximum when it fits, shrinks monotonically, and floors at the minimum', () => {
    const line = { text: '가나다라마바사 '.repeat(8).trim(), indentPt: 22 };
    expect(fitFontSize([line], box, { maxPt: 20, minPt: 12 })).toBe(20);
    const sizes = [1, 3, 6, 10, 20, 60].map((n) => fitFontSize(Array.from({ length: n }, () => line), box, { maxPt: 20, minPt: 12 }));
    for (let i = 1; i < sizes.length; i += 1) expect(sizes[i]).toBeLessThanOrEqual(sizes[i - 1]);
    expect(sizes[sizes.length - 1]).toBe(12);
    expect(fitFontSize([], box, { maxPt: 20, minPt: 12 })).toBe(20);
  });

  it('copes with degenerate boxes and bounds', () => {
    expect(fitFontSize([{ text: 'x', indentPt: 0 }], { w: 0, h: 0 }, { maxPt: 20, minPt: 12 })).toBe(12);
    expect(fitFontSize([{ text: 'x', indentPt: 0 }], box, { maxPt: 10, minPt: 30 })).toBe(10);
    expect(estimateLineCount('가', 20, Number.NaN)).toBeGreaterThanOrEqual(1);
  });
});
