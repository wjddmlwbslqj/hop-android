import { describe, expect, it } from 'vitest';
import { deckOf, para, sampleDeck, slideOf, textBox, titleBox } from '../test-support/deck-fixtures';
import { applyOutlineEdits, flattenDeckToOutline, type OutlineRow } from './slide-outline-model';
import type { PresentationDeck, TextElement } from './slide-model';
import { deriveSlideTitle, paragraphText } from './slide-text';

const KO = { lang: 'ko' as const };
const texts = (el: unknown): string[] => (el as TextElement).paragraphs.map(paragraphText);
const find = (deck: PresentationDeck, slideId: string, elId: string): TextElement =>
  deck.slides.find((s) => s.id === slideId)!.elements.find((e) => e.id === elId) as TextElement;

describe('flattenDeckToOutline', () => {
  it('lists slide titles, body paragraphs (bullet/text kinds) and optionally notes', () => {
    const rows = flattenDeckToOutline(sampleDeck());
    expect(rows.map((r) => `${r.level}:${r.kind}:${r.text}`)).toEqual([
      '0:title:2026 사업 계획',
      '1:text:발표자 홍길동 · 2026.01',
      '0:title:시장 현황',
      '1:bullet:시장 규모는 3.5조 원입니다.',
      '1:bullet:경쟁사는 5곳이며, 점유율은 상위 3사가 70%입니다.',
      '1:bullet:e.g. 해외 시장은 별도입니다.',
      '0:title:성과 요약',
    ]);
    expect(rows[3]).toMatchObject({ slideId: 's2', elementId: 'b2', paragraphIndex: 0, key: 's2/b2/0' });
    expect(rows[0]).toMatchObject({ key: 'slide:s1', slideId: 's1' });
    const withNotes = flattenDeckToOutline(sampleDeck(), { includeNotes: true });
    expect(withNotes.filter((r) => r.kind === 'notes').map((r) => [r.slideId, r.text])).toEqual([
      ['s1', '인사말을 합니다. 올해 목표를 소개합니다.'], ['s2', '핵심은 점유율 확대입니다.\n둘째 줄 노트.'], ['s3', ''],
    ]);
    expect(withNotes.find((r) => r.kind === 'notes')).toMatchObject({ key: 'notes:s1', level: 1 });
  });

  it('maps TextParagraph.level to row depth, skips blank paragraphs and collapses whitespace', () => {
    const deck = deckOf([slideOf('a', 'A', [
      titleBox('t', 'A'),
      textBox('b', [para('첫째\n줄', { bullet: 'bullet' }), para('  ', { bullet: 'bullet' }), para('깊은', { bullet: 'bullet', level: 3 }), para('과도', { bullet: 'bullet', level: 40 })]),
    ])]);
    expect(flattenDeckToOutline(deck).slice(1).map((r) => [r.level, r.text, r.paragraphIndex])).toEqual([[1, '첫째 줄', 0], [4, '깊은', 2], [9, '과도', 3]]);
  });

  it('copes with empty decks and slides without text', () => {
    expect(flattenDeckToOutline(deckOf([]))).toEqual([]);
    const rows = flattenDeckToOutline(deckOf([slideOf('x', '', [])]), { includeNotes: true });
    expect(rows.map((r) => r.kind)).toEqual(['title', 'notes']);
  });
});

describe('applyOutlineEdits', () => {
  it('returns the very same deck for unchanged rows', () => {
    const deck = sampleDeck();
    for (const includeNotes of [false, true]) {
      const res = applyOutlineEdits(deck, flattenDeckToOutline(deck, { includeNotes }), { ...KO, includeNotes });
      expect(res.changed).toBe(false);
      expect(res.deck).toBe(deck);
    }
  });

  it('edits a bullet and a title in place, keeping formatting, other elements and untouched slides', () => {
    const deck = sampleDeck();
    const rows = flattenDeckToOutline(deck).map((r) => (r.key === 's2/b2/1' ? { ...r, text: '경쟁사는 4곳입니다.' } : r.key === 'slide:s2' ? { ...r, text: '시장 분석' } : r));
    const res = applyOutlineEdits(deck, rows, KO);
    expect(res.changed).toBe(true);
    expect(res.createdSlideIds).toEqual([]);
    expect(res.removedSlideIds).toEqual([]);
    const s2 = res.deck.slides[1];
    expect(texts(find(res.deck, 's2', 'b2'))).toEqual(['시장 규모는 3.5조 원입니다.', '경쟁사는 4곳입니다.', 'e.g. 해외 시장은 별도입니다.']);
    expect(find(res.deck, 's2', 'b2').paragraphs[1].bullet).toBe('bullet');
    expect(find(res.deck, 's2', 'b2').paragraphs[1].runs[0]).toMatchObject({ fontSize: 18, fontFamily: '맑은 고딕' });
    expect(deriveSlideTitle(s2)).toBe('시장 분석');
    expect(s2.title).toBe('시장 분석');
    expect(s2.elements.find((e) => e.kind === 'table')).toBe(deck.slides[1].elements.find((e) => e.kind === 'table'));
    expect(res.deck.slides[0]).toBe(deck.slides[0]);
    expect(res.deck.slides[2]).toBe(deck.slides[2]);
    // The input deck is never mutated.
    expect(texts(find(deck, 's2', 'b2'))[1]).toBe('경쟁사는 5곳이며, 점유율은 상위 3사가 70%입니다.');
    expect(deck.slides[1].title).toBe('시장 현황');
  });

  it('adds, indents, removes and reorders bullets', () => {
    const deck = sampleDeck();
    const rows = flattenDeckToOutline(deck);
    const at = rows.findIndex((r) => r.key === 's2/b2/0');
    const edited: OutlineRow[] = [
      ...rows.slice(0, at + 1),
      { key: 'n1', kind: 'bullet', level: 2, text: '세부 항목', slideId: null },
      ...rows.slice(at + 1).filter((r) => r.key !== 's2/b2/2'),
    ];
    const res = applyOutlineEdits(deck, edited, KO);
    const body = find(res.deck, 's2', 'b2');
    expect(texts(body)).toEqual(['시장 규모는 3.5조 원입니다.', '세부 항목', '경쟁사는 5곳이며, 점유율은 상위 3사가 70%입니다.']);
    expect(body.paragraphs.map((p) => p.level ?? 0)).toEqual([0, 1, 0]);
    expect(body.paragraphs[1].bullet).toBe('bullet');
    const swapped = rows.map((r) => r).filter((r) => r.slideId !== 's2' || r.kind === 'title');
    const s2Rows = rows.filter((r) => r.slideId === 's2' && r.kind !== 'title').reverse();
    const idx = swapped.findIndex((r) => r.key === 'slide:s2');
    swapped.splice(idx + 1, 0, ...s2Rows);
    expect(texts(find(applyOutlineEdits(deck, swapped, KO).deck, 's2', 'b2'))[0]).toBe('e.g. 해외 시장은 별도입니다.');
  });

  it('creates a slide for a new level-0 row, with bullets and a notes row', () => {
    const deck = sampleDeck();
    const rows = flattenDeckToOutline(deck, { includeNotes: true });
    const after = rows.findIndex((r) => r.key === 'notes:s2');
    const edited: OutlineRow[] = [
      ...rows.slice(0, after + 1),
      { key: 'n:t', kind: 'title', level: 0, text: '새 안건', slideId: null },
      { key: 'n:b1', kind: 'bullet', level: 1, text: '첫째 포인트', slideId: null },
      { key: 'n:b2', kind: 'bullet', level: 2, text: '세부', slideId: null },
      { key: 'n:n', kind: 'notes', level: 1, text: '말할 내용\n둘째 줄', slideId: null },
      ...rows.slice(after + 1),
    ];
    const res = applyOutlineEdits(deck, edited, { ...KO, includeNotes: true });
    expect(res.deck.slides.map((s) => s.id).slice(0, 2)).toEqual(['s1', 's2']);
    expect(res.createdSlideIds).toHaveLength(1);
    const created = res.deck.slides[2];
    expect(created.id).toBe(res.createdSlideIds[0]);
    expect(created.title).toBe('새 안건');
    expect(created.notes).toBe('말할 내용\n둘째 줄');
    const body = created.elements.find((e) => e.kind === 'text' && e.paragraphs.length === 2) as TextElement;
    expect(texts(body)).toEqual(['첫째 포인트', '세부']);
    expect(body.paragraphs.map((p) => p.level ?? 0)).toEqual([0, 1]);
    expect(res.deck.slides[3].id).toBe('s3');
  });

  it('deletes a slide whose title row disappeared; its bullets move to the previous slide', () => {
    const deck = sampleDeck();
    const rows = flattenDeckToOutline(deck).filter((r) => r.key !== 'slide:s2');
    const res = applyOutlineEdits(deck, rows, KO);
    expect(res.removedSlideIds).toEqual(['s2']);
    expect(res.deck.slides.map((s) => s.id)).toEqual(['s1', 's3']);
    const sub = res.deck.slides[0].elements.filter((e) => e.kind === 'text');
    expect(sub.flatMap(texts)).toEqual(expect.arrayContaining(['시장 규모는 3.5조 원입니다.']));
  });

  it('deleting slide and its bullets together removes both', () => {
    const deck = sampleDeck();
    const rows = flattenDeckToOutline(deck).filter((r) => r.slideId !== 's2');
    const res = applyOutlineEdits(deck, rows, KO);
    expect(res.deck.slides.map((s) => s.id)).toEqual(['s1', 's3']);
    expect(JSON.stringify(res.deck.slides[0])).not.toContain('시장 규모');
  });

  it('reorders slides by row order and keeps the active slide active', () => {
    const base = sampleDeck();
    const deck: PresentationDeck = { ...base, activeSlideIndex: 2 };
    const rows = flattenDeckToOutline(deck);
    const moved = [...rows.filter((r) => r.slideId === 's3'), ...rows.filter((r) => r.slideId !== 's3')];
    const res = applyOutlineEdits(deck, moved, KO);
    expect(res.deck.slides.map((s) => s.id)).toEqual(['s3', 's1', 's2']);
    expect(res.deck.activeSlideIndex).toBe(0);
    expect(res.deck.slides[0]).toBe(deck.slides[2]);
    expect(res.changed).toBe(true);
  });

  it('notes rows set Slide.notes by slideId, ignored without includeNotes, kept when the row is absent', () => {
    const deck = sampleDeck();
    const rows = flattenDeckToOutline(deck, { includeNotes: true }).map((r) => (r.key === 'notes:s3' ? { ...r, text: '새 노트\r\n두 줄' } : r));
    const res = applyOutlineEdits(deck, rows, { ...KO, includeNotes: true });
    expect(res.deck.slides[2].notes).toBe('새 노트\n두 줄');
    expect(res.deck.slides[0]).toBe(deck.slides[0]);
    expect(applyOutlineEdits(deck, rows, KO).deck).toBe(deck);
    const noRow = flattenDeckToOutline(deck, { includeNotes: true }).filter((r) => r.key !== 'notes:s1');
    expect(applyOutlineEdits(deck, noRow, { ...KO, includeNotes: true }).deck.slides[0].notes).toBe(deck.slides[0].notes);
  });

  it('a notes row keeps belonging to its slide when a bullet is promoted in the middle of that slide', () => {
    const deck = sampleDeck();
    const rows = flattenDeckToOutline(deck, { includeNotes: true });
    const at = rows.findIndex((r) => r.key === 's2/b2/1');
    const promoted: OutlineRow[] = rows.slice();
    promoted[at] = { key: 'p1', kind: 'title', level: 0, text: '경쟁 구도', slideId: null };
    const res = applyOutlineEdits(deck, promoted, { ...KO, includeNotes: true });
    expect(res.deck.slides.map(deriveSlideTitle)).toEqual(['2026 사업 계획', '시장 현황', '경쟁 구도', '성과 요약']);
    expect(res.deck.slides[1].notes).toBe('핵심은 점유율 확대입니다.\n둘째 줄 노트.');
    expect(res.deck.slides[2].notes).toBe('');
    const promotedTexts = res.deck.slides[2].elements.flatMap((e) => (e.kind === 'text' ? texts(e) : []));
    expect(promotedTexts).toContain('e.g. 해외 시장은 별도입니다.');
    expect(texts(find(res.deck, 's2', 'b2'))).toEqual(['시장 규모는 3.5조 원입니다.']);
  });

  it('adds a body to a slide that has none, and a title to an untitled slide', () => {
    const deck = deckOf([slideOf('a', '', [])]);
    const rows: OutlineRow[] = [
      { key: 'slide:a', kind: 'title', level: 0, text: '제목만 있던 슬라이드', slideId: 'a' },
      { key: 'x1', kind: 'bullet', level: 1, text: '내용 1', slideId: null },
      { key: 'x2', kind: 'bullet', level: 1, text: '내용 2', slideId: null },
    ];
    const res = applyOutlineEdits(deck, rows, KO);
    const slide = res.deck.slides[0];
    expect(slide.id).toBe('a');
    expect(deriveSlideTitle(slide)).toBe('제목만 있던 슬라이드');
    expect(slide.elements.flatMap((e) => (e.kind === 'text' ? texts(e) : []))).toContain('내용 1');
  });

  it('refuses an outline without any slide row and survives hostile rows', () => {
    const deck = sampleDeck();
    expect(applyOutlineEdits(deck, [], KO)).toMatchObject({ rejected: 'empty', changed: false, deck });
    const hostile: OutlineRow[] = [
      { key: 'h0', kind: 'bullet', level: 99, text: '고아 행', slideId: 'does-not-exist', elementId: 'nope', paragraphIndex: 7 },
      { key: 'h1', kind: 'title', level: 0, text: '<b>x</b>\u0000 \n', slideId: 's1' },
      { key: 'h2', kind: 'title', level: 0, text: '중복', slideId: 's1' },
      { key: 'h3', kind: 'bullet', level: 1, text: '   ', slideId: null },
      { key: 'h4', kind: 'notes', level: 1, text: 'x', slideId: 'ghost' },
    ];
    const res = applyOutlineEdits(deck, hostile, { ...KO, includeNotes: true });
    expect(res.deck.slides.length).toBe(3);
    expect(new Set(res.deck.slides.map((s) => s.id)).size).toBe(3);
    expect(JSON.stringify(res.deck)).not.toContain('\u0000');
  });

  it('new text rows (kind text) get no bullet, new bullet rows copy the neighbouring bullet format', () => {
    const deck = sampleDeck();
    const rows = flattenDeckToOutline(deck);
    const at = rows.findIndex((r) => r.key === 's2/b2/2');
    const edited = [...rows.slice(0, at + 1), { key: 'n1', kind: 'text' as const, level: 1, text: '메모', slideId: null }, { key: 'n2', kind: 'bullet' as const, level: 1, text: '항목', slideId: null }, ...rows.slice(at + 1)];
    const body = find(applyOutlineEdits(deck, edited, KO).deck, 's2', 'b2');
    expect(body.paragraphs.slice(3).map((p) => [paragraphText(p), p.bullet])).toEqual([['메모', 'none'], ['항목', 'bullet']]);
  });
});
