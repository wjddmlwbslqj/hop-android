import { describe, expect, it } from 'vitest';
import type { DocOutlineEntry, DocOutlineSource } from '../bridges/doc-outline-source';
import type { TextElement } from '../../presentation/model/slide-model';
import {
  createDeckFromDocument, documentStem, planDeckDraft, safeDeckFileName, MAX_PREVIEW_ROWS,
  type DocToDeckInput, type DocToDeckLabels,
} from './doc-to-deck-model';
import { MAX_DECK_SLIDES, normalizeDocToDeckOptions } from './doc-to-deck-options';

const labels: DocToDeckLabels = { intro: '개요', chunkTitle: (n) => `내용 ${n}`, untitled: '제목 없음' };
const h = (level: 1 | 2 | 3, text: string, auto = false): DocOutlineEntry => ({ kind: 'heading', level, text, auto });
const p = (text: string, extra: Partial<Extract<DocOutlineEntry, { kind: 'paragraph' }>> = {}): DocOutlineEntry => ({
  kind: 'paragraph', text, listed: false, level: 0, ...extra,
});

function source(entries: DocOutlineEntry[], patch: Partial<DocOutlineSource> = {}): DocOutlineSource {
  return {
    entries,
    paragraphsTotal: entries.length,
    paragraphsScanned: entries.length,
    capped: { paragraphs: false, chars: false, time: false, paragraphText: false },
    cancelled: false,
    ...patch,
  };
}

const input = (entries: DocOutlineEntry[], fileName = '사업계획.hwpx', patch: Partial<DocOutlineSource> = {}): DocToDeckInput => ({
  source: source(entries, patch), fileName, lang: 'ko', labels,
});

const titles = (i: DocToDeckInput, o = {}) => planDeckDraft(i, o).preview.slides.map((s) => `${s.kind}:${s.title}`);
const bodyOf = (slide: { elements: unknown[] }): string[] =>
  (slide.elements as TextElement[]).filter((e) => e.kind === 'text').flatMap((e) => e.paragraphs.map((q) => q.runs.map((r) => r.text).join('')));

describe('normalizeDocToDeckOptions', () => {
  it('clamps and validates', () => {
    expect(normalizeDocToDeckOptions({ maxBullets: 99, themeId: 'nope' as never, coverSlide: 'x' as never })).toMatchObject({
      maxBullets: 8, themeId: 'clean', coverSlide: true,
    });
    expect(normalizeDocToDeckOptions({ maxBullets: 0 }).maxBullets).toBe(3);
    expect(normalizeDocToDeckOptions({ maxBullets: Number.NaN }).maxBullets).toBe(6);
    expect(normalizeDocToDeckOptions({ themeId: 'midnight', notesFromBody: true })).toMatchObject({ themeId: 'midnight', notesFromBody: true });
    expect(normalizeDocToDeckOptions({ title: 'x'.repeat(500) }).title).toHaveLength(200);
    expect(normalizeDocToDeckOptions(null as never).themeId).toBe('clean');
  });
});

describe('titles and file names', () => {
  it('derives the document stem and a safe .pptx name', () => {
    expect(documentStem('C:\\docs\\Plan.v2.hwpx')).toBe('Plan.v2');
    expect(documentStem('/a/b/보고서.docx')).toBe('보고서');
    expect(documentStem('')).toBe('');
    // one shared sanitizer (presentation/io/file-name.ts): illegal characters become "_" like in every other export
    expect(safeDeckFileName('A/B:C*D?')).toBe('A_B_C_D_.pptx');
    expect(safeDeckFileName('...')).toBe('');
    expect(safeDeckFileName('CON')).toBe('_CON.pptx');
    expect(safeDeckFileName('con.report')).toBe('_con.report.pptx');
    expect(safeDeckFileName('name.pptx')).toBe('name.pptx');
    expect(safeDeckFileName('x\u202eexe')).toBe('x_exe.pptx');
    expect(safeDeckFileName('끝점. ')).toBe('끝점.pptx');
    // the whole name stays within the 255-byte limit of ext4 / APFS / Android (not 80 code points)
    expect(new TextEncoder().encode(safeDeckFileName('가'.repeat(300))).length).toBeLessThanOrEqual(255);
    expect(safeDeckFileName('😀😀')).toBe('😀😀.pptx');
  });
});

describe('planDeckDraft: headings', () => {
  const doc = [
    h(1, '2026 사업 계획'),
    p('개요 문단입니다.'),
    h(2, '시장 현황'),
    p('시장 규모는 3.5조 원입니다. 성장률은 8%입니다.'),
    h(3, '세부 항목'),
    p('하위 설명'),
    h(2, '추진 전략'),
    p('점유율을 확대합니다.', { listed: true }),
    p('채널을 다변화합니다.', { listed: true, level: 1 }),
  ];

  it('uses the only level-1 heading as the presentation title and cover', () => {
    const plan = planDeckDraft(input(doc));
    expect(plan.preview.title).toBe('2026 사업 계획');
    expect(plan.preview.defaultTitle).toBe('2026 사업 계획');
    expect(titles(input(doc))).toEqual(['title:2026 사업 계획', 'content:개요', 'content:시장 현황', 'content:추진 전략']);
    expect(plan.preview.counts).toEqual({ h1: 1, h2: 2, h3: 1, paragraphs: 5 });
    expect(plan.preview.notices).toEqual([]);
    expect(plan.preview.structure).toBe('headings');
  });

  it('level-3 headings become sub-heading bullets with indented body', () => {
    const slide = planDeckDraft(input(doc)).draft.slides.find((s) => s.title === '시장 현황');
    expect(slide?.bullets).toEqual([
      { text: '시장 규모는 3.5조 원입니다.', level: 0 },
      { text: '성장률은 8%입니다.', level: 0 },
      { text: '세부 항목', level: 0 },
      { text: '하위 설명', level: 1 },
    ]);
  });

  it('falls back to the file name when there are several level-1 headings and makes section slides', () => {
    const entries = [h(1, '제1장 서론'), p('서론 본문입니다.'), h(1, '제2장 본론'), h(2, '2.1 배경'), p('배경 설명입니다.')];
    const plan = planDeckDraft(input(entries, '사업계획.hwpx'));
    expect(plan.preview.title).toBe('사업계획');
    expect(titles(input(entries, '사업계획.hwpx'))).toEqual([
      'title:사업계획', 'section:제1장 서론', 'content:제1장 서론', 'section:제2장 본론', 'content:2.1 배경',
    ]);
  });

  it('without a file name or heading it uses the untitled label', () => {
    expect(planDeckDraft(input([h(1, 'A'), h(1, 'B')], '')).preview.title).toBe('제목 없음');
  });

  it('options: cover off keeps the only level-1 heading as a section slide', () => {
    expect(titles(input(doc), { coverSlide: false })).toEqual([
      'section:2026 사업 계획', 'content:2026 사업 계획', 'content:시장 현황', 'content:추진 전략',
    ]);
  });

  it('options: section slides off turns level-1 headings into content slides', () => {
    const entries = [h(1, 'A 장'), p('a 본문입니다.'), h(1, 'B 장'), p('b 본문입니다.')];
    expect(titles(input(entries, 'doc.docx'), { sectionSlides: false })).toEqual(['title:doc', 'content:A 장', 'content:B 장']);
  });

  it('options: a typed title replaces the default and keeps the heading as a slide', () => {
    const plan = planDeckDraft(input(doc), { title: '  내 발표  ' });
    expect(plan.preview.title).toBe('내 발표');
    expect(plan.preview.defaultTitle).toBe('2026 사업 계획');
    expect(titles(input(doc), { title: '내 발표' })).toEqual([
      'title:내 발표', 'section:2026 사업 계획', 'content:2026 사업 계획', 'content:시장 현황', 'content:추진 전략',
    ]);
    expect(titles(input(doc), { title: '2026 사업 계획' })[0]).toBe('title:2026 사업 계획');
    expect(titles(input(doc), { title: '2026 사업 계획' })).toHaveLength(4);
  });

  it('options: max bullets continues on a "Title (2)" slide', () => {
    const entries = [h(2, '긴 목록'), ...Array.from({ length: 7 }, (_v, i) => p(`항목 ${i + 1}`, { listed: true }))];
    const plan = planDeckDraft(input(entries), { maxBullets: 3, coverSlide: false });
    expect(plan.preview.slides.map((s) => `${s.title}:${s.bullets}`)).toEqual(['긴 목록:3', '긴 목록 (2):3', '긴 목록 (3):1']);
  });

  it('options: notes from body fills the speaker notes', () => {
    const plan = planDeckDraft(input(doc), { notesFromBody: true });
    const market = plan.draft.slides.find((s) => s.title === '시장 현황');
    expect(market?.notes).toContain('시장 규모는 3.5조 원입니다. 성장률은 8%입니다.');
    expect(planDeckDraft(input(doc)).draft.slides.every((s) => s.notes === '')).toBe(true);
  });

  it('options: automatic headings can be switched off and become body text', () => {
    const entries = [h(2, '1.1 자동 감지', true), p('본문입니다.'), h(1, '진짜 제목'), p('이어지는 본문입니다.')];
    expect(titles(input(entries, 'a.docx'), { includeAutoHeadings: true })).toContain('content:1.1 자동 감지');
    const off = planDeckDraft(input(entries, 'a.docx'), { includeAutoHeadings: false });
    expect(off.preview.slides.map((s) => s.title)).not.toContain('1.1 자동 감지');
    expect(off.draft.slides.flatMap((s) => s.bullets.map((b) => b.text))).toContain('1.1 자동 감지');
    expect(off.preview.counts.h2).toBe(0);
  });

  it('duplicate headings stay separate slides', () => {
    const entries = [h(2, '요약'), p('첫 번째입니다.'), h(2, '요약'), p('두 번째입니다.')];
    expect(planDeckDraft(input(entries), { coverSlide: false }).preview.slides.map((s) => s.title)).toEqual(['요약', '요약']);
  });

  it('a heading without body is a title-only slide', () => {
    const plan = planDeckDraft(input([h(2, '빈 제목'), h(2, '다음')]), { coverSlide: false });
    expect(plan.preview.slides.map((s) => s.bullets)).toEqual([0, 0]);
  });

  it('Korean numbered headings keep their numbering in the titles', () => {
    const entries = [h(1, '제1장 총칙'), h(2, '제1조 목적'), p('이 규정은 목적을 정한다.'), h(2, '1.2 적용 범위'), h(3, '가. 대상', true)];
    expect(titles(input(entries, 'r.hwp'), { coverSlide: false }).slice(0, 3)).toEqual(['section:제1장 총칙', 'content:제1조 목적', 'content:1.2 적용 범위']);
  });

  it('level-3 headings become their own slides when there are no level-2 headings', () => {
    const entries = [h(3, '첫째'), p('첫째 내용입니다.'), h(3, '둘째'), p('둘째 내용입니다.')];
    const plan = planDeckDraft(input(entries, 'x.docx'), { coverSlide: false });
    expect(plan.preview.slides.map((s) => s.title)).toEqual(['첫째', '둘째']);
    expect(plan.preview.notices.map((n) => n.code)).toEqual(['level3-promoted']);
    // with level-2 headings present level 3 stays a bullet
    const withH2 = planDeckDraft(input([h(2, 'A'), h(3, 'a'), p('내용입니다.')], 'x.docx'), { coverSlide: false });
    expect(withH2.preview.slides).toHaveLength(1);
    expect(withH2.preview.notices).toEqual([]);
  });

  it('text before the first heading goes on the overview slide', () => {
    const entries = [p('머리말 문단입니다.'), h(2, '본문')];
    expect(titles(input(entries, 'x.docx'), { coverSlide: false })[0]).toBe('content:개요');
  });
});

describe('planDeckDraft: no headings', () => {
  const paragraphs = Array.from({ length: 10 }, (_v, i) => p(`문장 하나입니다. 문장 둘입니다. 문장 셋입니다 ${i}.`));

  it('groups paragraphs by expected bullets and says so', () => {
    const plan = planDeckDraft(input(paragraphs, '메모.docx'), { maxBullets: 6 });
    expect(plan.preview.structure).toBe('paragraphs');
    expect(plan.preview.notices.map((n) => n.code)).toEqual(['no-headings']);
    expect(plan.preview.title).toBe('메모');
    expect(plan.preview.slides[0]).toMatchObject({ kind: 'title', title: '메모' });
    const groups = plan.preview.slides.filter((s) => s.kind === 'content');
    expect(groups.map((s) => s.title)).toEqual(['내용 1', '내용 2', '내용 3', '내용 4', '내용 5']);
    expect(groups.every((s) => s.bullets <= 6)).toBe(true);
    expect(plan.preview.counts).toEqual({ h1: 0, h2: 0, h3: 0, paragraphs: 10 });
  });

  it('groups list items one bullet each', () => {
    const items = Array.from({ length: 9 }, (_v, i) => p(`항목 ${i}`, { listed: true }));
    const slides = planDeckDraft(input(items, 'l.docx'), { maxBullets: 4, coverSlide: false }).preview.slides;
    expect(slides.map((s) => s.bullets)).toEqual([4, 4, 1]);
  });

  it('a single huge paragraph still produces slides (continuation titles)', () => {
    const sentence = Array.from({ length: 30 }, (_v, i) => `문장 ${i}입니다.`).join(' ');
    const plan = planDeckDraft(input([p(sentence)], 'h.docx'), { coverSlide: false });
    expect(plan.preview.slides.map((s) => s.title)).toEqual(['내용 1', '내용 1 (2)', '내용 1 (3)', '내용 1 (4)', '내용 1 (5)']);
  });
});

describe('empty documents and hostile text', () => {
  it('an empty document cannot become a deck', () => {
    const result = createDeckFromDocument(input([]));
    expect(result).toMatchObject({ ok: false, reason: 'empty' });
    expect(result.preview.structure).toBe('empty');
    expect(result.preview.slideCount).toBe(0);
  });

  it('whitespace-only entries count as empty', () => {
    expect(createDeckFromDocument(input([p('   '), h(2, '\u200b'), p('\u0000')])).ok).toBe(false);
  });

  it('emoji and surrogate pairs survive titles and bullets', () => {
    const result = createDeckFromDocument(input([h(1, '🚀 출시 계획'), h(2, '🎯 목표'), p('성장 😀😀😀 달성합니다.')], 'e.docx'));
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.deck.slides.map((s) => s.title)).toEqual(['🚀 출시 계획', '🎯 목표']);
    expect(result.deck.title).toBe('🚀 출시 계획.pptx');
    expect(bodyOf(result.deck.slides[1]).join('\n')).toContain('성장 😀😀😀 달성합니다.');
  });

  it('regex / markup / path-like text is just text', () => {
    const nasty = '<img src=x onerror=alert(1)> $& ${x} ../../etc/passwd (a|b)*';
    const result = createDeckFromDocument(input([h(2, nasty), p(nasty)], '..\\..\\x.docx'), { coverSlide: false });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.deck.slides[0].title).toBe(nasty);
    expect(result.name).toMatch(/\.pptx$/);
    expect(result.name).not.toMatch(/[\\/]/);
  });
});

describe('truncation and capped sources', () => {
  it('flags the 200 slide limit and keeps the preview list short', () => {
    const entries = Array.from({ length: 500 }, (_v, i) => h(2, `제목 ${i + 1}`));
    const plan = planDeckDraft(input(entries, 'big.docx'), { coverSlide: false });
    expect(plan.preview.slideCount).toBe(MAX_DECK_SLIDES);
    expect(plan.preview.slides).toHaveLength(MAX_PREVIEW_ROWS);
    expect(plan.preview.hiddenSlides).toBe(MAX_DECK_SLIDES - MAX_PREVIEW_ROWS);
    expect(plan.preview.notices).toContainEqual({ code: 'truncated-slides', severity: 'warn', max: MAX_DECK_SLIDES });
  });

  it('passes the collector caps through as warnings', () => {
    const plan = planDeckDraft(input([h(2, 'A'), p('본문입니다.')], 'x.docx', {
      paragraphsTotal: 90000, paragraphsScanned: 20000,
      capped: { paragraphs: true, chars: true, time: false, paragraphText: true },
    }));
    expect(plan.preview.notices.map((n) => n.code)).toEqual(['capped-paragraphs', 'capped-chars', 'capped-paragraph-text']);
    expect(plan.preview.notices[0]).toMatchObject({ scanned: 20000, total: 90000 });
    const timed = planDeckDraft(input([h(2, 'A')], 'x.docx', { capped: { paragraphs: false, chars: false, time: true, paragraphText: false } }));
    expect(timed.preview.notices.map((n) => n.code)).toEqual(['capped-paragraphs']);
  });
});

describe('createDeckFromDocument', () => {
  const entries = [
    h(1, '분기 보고'), p('요약 문단입니다.'), h(2, '실적'), p('매출은 12% 늘었습니다. 비용은 줄었습니다.'),
    h(2, '계획'), p('다음 분기에 확장합니다.', { listed: true }),
  ];

  it('builds a valid deck with titles, bodies, theme, and a pptx name', () => {
    const result = createDeckFromDocument(input(entries, '보고.docx'), { themeId: 'midnight' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const { deck } = result;
    expect(deck.themeId).toBe('midnight');
    expect(deck.title).toBe('분기 보고.pptx');
    expect(result.name).toBe('분기 보고.pptx');
    expect(deck.slides.map((s) => s.title)).toEqual(['분기 보고', '개요', '실적', '계획']);
    expect(bodyOf(deck.slides[2])).toEqual(['실적', '매출은 12% 늘었습니다.', '비용은 줄었습니다.']);
    expect(bodyOf(deck.slides[3])).toEqual(['계획', '다음 분기에 확장합니다.']);
    expect(deck.slides.every((s) => s.title.length > 0)).toBe(true);
    expect(result.preview.slideCount).toBe(4);
    expect(result.preview.bulletCount).toBe(1 + 2 + 1);
  });

  it('is deterministic apart from generated ids and does not mutate the source', () => {
    const src = input(entries, '보고.docx');
    const before = JSON.stringify(src);
    const a = createDeckFromDocument(src);
    const b = createDeckFromDocument(src);
    expect(JSON.stringify(src)).toBe(before);
    expect(a.ok && b.ok && a.deck.slides.map((s) => s.title)).toEqual(b.ok && a.ok && b.deck.slides.map((s) => s.title));
  });

  it('uses the English placeholders for lang en', () => {
    const result = createDeckFromDocument({ ...input([h(2, 'Goals'), p('Grow.')]), lang: 'en' }, { coverSlide: false });
    expect(result.ok && result.deck.slides[0].title).toBe('Goals');
  });

  it('handles 3000 paragraphs inside a small time budget', () => {
    const many: DocOutlineEntry[] = [];
    for (let i = 0; i < 300; i += 1) {
      many.push(h(2, `절 ${i + 1}`));
      for (let k = 0; k < 9; k += 1) many.push(p(`절 ${i + 1}의 ${k + 1}번째 문단입니다. 두 번째 문장도 있습니다.`));
    }
    expect(many).toHaveLength(3000);
    const started = performance.now();
    const plan = planDeckDraft(input(many, 'many.docx'));
    const result = createDeckFromDocument(input(many, 'many.docx'));
    const elapsed = performance.now() - started;
    expect(plan.preview.slideCount).toBe(MAX_DECK_SLIDES);
    expect(result.ok && result.deck.slides.length).toBe(MAX_DECK_SLIDES);
    expect(elapsed).toBeLessThan(2500);
  });
});
