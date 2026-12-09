import { describe, expect, it } from 'vitest';
import type { DocxBlock, DocxParagraph, DocxTable } from '../../core/docx/docx-model';
import { bodyBox, deckOf, sampleDeck, slideOf, textBox, titleBox } from '../test-support/deck-fixtures';
import {
  buildHandoutModel, handoutToDocxDocument, normalizeSlidesPerPage, type HandoutBlock, type HandoutImage, type HandoutOptions,
} from './deck-handout';

const labels = { notes: '메모', slide: (i: number) => `슬라이드 ${i}` };
const base: HandoutOptions = { labels, includeNotes: true, includeThumbnails: true };

function kinds(blocks: HandoutBlock[]): string[] {
  return blocks.map((b) => (b.kind === 'heading' ? `h${b.level}` : b.kind));
}

describe('buildHandoutModel', () => {
  it('lays out heading, thumbnail, content and notes per slide', () => {
    const model = buildHandoutModel(sampleDeck(), base);
    expect(model[0]).toEqual({ kind: 'heading', level: 1, text: '테스트' });
    expect(model[1]).toEqual({ kind: 'heading', level: 2, text: '1. 2026 사업 계획' });
    expect(model[2]).toMatchObject({ kind: 'image', slideId: 's1', widthFraction: 0.7 });
    expect(kinds(model).slice(0, 8)).toEqual(['h1', 'h2', 'image', 'paragraph', 'h3', 'paragraph', 'pageBreak', 'h2']);
    expect(model[4]).toEqual({ kind: 'heading', level: 3, text: '메모' });
    const slide2 = model.filter((b) => b.kind === 'list');
    expect(slide2).toHaveLength(1);
    expect(slide2[0]).toMatchObject({ items: [{ text: '시장 규모는 3.5조 원입니다.', level: 0, ordered: false }, expect.anything(), expect.anything()] });
  });

  it('splits multi-line notes into note paragraphs', () => {
    const notes = buildHandoutModel(sampleDeck(), base).filter((b) => b.kind === 'paragraph' && b.tone === 'note').map((b) => (b as { text: string }).text);
    expect(notes).toEqual(['인사말을 합니다. 올해 목표를 소개합니다.', '핵심은 점유율 확대입니다.', '둘째 줄 노트.']);
  });

  it('turns tables and charts into table blocks (chart title becomes a strong paragraph)', () => {
    const model = buildHandoutModel(sampleDeck(), { ...base, includeNotes: false });
    const tables = model.filter((b) => b.kind === 'table') as Array<Extract<HandoutBlock, { kind: 'table' }>>;
    expect(tables).toHaveLength(2);
    expect(tables[0].rows[1]).toEqual(['1분기', '120']);
    expect(tables[1].rows).toEqual([['', '목표', '실적'], ['1분기', '10', '12'], ['2분기', '20.5', '18']]);
    expect(model).toContainEqual({ kind: 'paragraph', text: '분기 실적', tone: 'strong' });
  });

  it('puts page breaks between groups only, never first and never trailing', () => {
    const four = deckOf([1, 2, 3, 4, 5].map((n) => slideOf(`s${n}`, `제목 ${n}`, [titleBox(`t${n}`, `제목 ${n}`)])));
    for (const [perPage, breaks] of [[1, 4], [2, 2], [3, 1], [6, 0]] as const) {
      const model = buildHandoutModel(four, { ...base, slidesPerPage: perPage, includeNotes: false, includeThumbnails: false });
      expect(model.filter((b) => b.kind === 'pageBreak')).toHaveLength(breaks);
      expect(model[0].kind).not.toBe('pageBreak');
      expect(model[model.length - 1].kind).not.toBe('pageBreak');
      model.forEach((b, i) => { if (b.kind === 'pageBreak') expect(model[i + 1]).toMatchObject({ kind: 'heading', level: 2 }); });
    }
  });

  it('scales thumbnails down as more slides share a page and supports thumbnail-only sheets', () => {
    const model = buildHandoutModel(sampleDeck(), { ...base, slidesPerPage: 6, includeContent: false, includeNotes: false });
    expect(kinds(model)).toEqual(['h1', 'h2', 'image', 'h2', 'image', 'h2', 'image']);
    expect((model[2] as { widthFraction: number }).widthFraction).toBeLessThan(0.3);
  });

  it('falls back to the slide label for untitled slides and honours slideNumbers/includeDeckTitle', () => {
    const deck = deckOf([slideOf('x', '', [textBox('a', [''])])], '   ');
    const model = buildHandoutModel(deck, { ...base, includeThumbnails: false });
    expect(model).toEqual([{ kind: 'heading', level: 2, text: '1. 슬라이드 1' }]);
    const plain = buildHandoutModel(sampleDeck(), { ...base, slideNumbers: false, includeDeckTitle: false, includeThumbnails: false });
    expect(plain[0]).toEqual({ kind: 'heading', level: 2, text: '2026 사업 계획' });
  });

  it('keeps ordered and bullet items of one text box in a single list block with levels', () => {
    const deck = deckOf([slideOf('s', '목록', [
      titleBox('t', '목록'),
      bodyBox('b', ['하나', '둘'], 2, 'number'),
    ])]);
    const list = buildHandoutModel(deck, { ...base, includeThumbnails: false, includeNotes: false }).find((b) => b.kind === 'list');
    expect(list).toEqual({ kind: 'list', items: [{ text: '하나', level: 0, ordered: true }, { text: '둘', level: 0, ordered: true }] });
  });

  it('handles an empty deck and normalises slidesPerPage', () => {
    expect(buildHandoutModel(deckOf([], ''), base)).toEqual([]);
    expect([normalizeSlidesPerPage(undefined), normalizeSlidesPerPage(4), normalizeSlidesPerPage(2), normalizeSlidesPerPage(6), normalizeSlidesPerPage(Number.NaN)]).toEqual([1, 1, 2, 6, 1]);
  });
});

describe('handoutToDocxDocument', () => {
  const png: HandoutImage = { bytes: new Uint8Array([1, 2, 3]), widthPx: 640, heightPx: 360 };
  const images = new Map([['s1', png], ['s2', png], ['s3', png]]);

  function build(opts: Partial<HandoutOptions> = {}, map = images): ReturnType<typeof handoutToDocxDocument> {
    return handoutToDocxDocument(buildHandoutModel(sampleDeck(), { ...base, ...opts }), { images: map });
  }

  it('maps headings to built-in styles and keeps Korean text intact', () => {
    const doc = build();
    const first = doc.blocks[0] as DocxParagraph;
    expect(first.runs[0].text).toBe('테스트');
    expect(first.runs[0].style).toMatchObject({ bold: true, fontSizeHu: 2600 });
    const h2 = doc.blocks[1] as DocxParagraph;
    expect(h2.runs[0]).toMatchObject({ text: '1. 2026 사업 계획', style: { fontSizeHu: 2000 } });
  });

  it('sizes images from the printable width and aspect ratio, as top-level paragraphs', () => {
    const doc = build();
    const img = (doc.blocks[2] as DocxParagraph).runs[0].image;
    const printable = doc.pageSetup.widthHu - doc.pageSetup.marginLeftHu - doc.pageSetup.marginRightHu;
    expect(img).toBeDefined();
    expect(img!.widthHu).toBe(Math.round(printable * 0.7));
    expect(img!.heightHu).toBe(Math.round((img!.widthHu * 360) / 640));
    expect(img!.natWidthPx).toBe(640);
    const inCells = doc.blocks.filter((b): b is DocxTable => b.kind === 'table').flatMap((t) => t.rows.flatMap((r) => r.cells.flatMap((c) => c.paragraphs.flatMap((p) => p.runs))));
    expect(inCells.some((r) => r.image)).toBe(false);
  });

  it('sets pageBreakBefore on the heading after a break and follows every table with a spacer paragraph', () => {
    const doc = build({ slidesPerPage: 1 });
    const flagged = doc.blocks.filter((b): b is DocxParagraph => b.kind === 'paragraph' && b.style.pageBreakBefore === true);
    expect(flagged).toHaveLength(2);
    expect(flagged.map((p) => p.runs[0].text)).toEqual(['2. 시장 현황', '3. 성과 요약']);
    doc.blocks.forEach((b: DocxBlock, i: number) => {
      if (b.kind === 'table') expect(doc.blocks[i + 1]).toMatchObject({ kind: 'paragraph', runs: [] });
    });
  });

  it('inserts an empty page-break paragraph when a break would directly follow a table', () => {
    const doc = handoutToDocxDocument([
      { kind: 'heading', level: 2, text: 'A' },
      { kind: 'pageBreak' },
      { kind: 'table', rows: [['x']], aligns: [], headerRow: false },
    ], { images: new Map() });
    expect(doc.blocks.map((b) => b.kind)).toEqual(['paragraph', 'paragraph', 'table', 'paragraph']);
    expect((doc.blocks[1] as DocxParagraph).style.pageBreakBefore).toBe(true);
  });

  it('formats table header rows, alignment and multi-line cells', () => {
    const doc = handoutToDocxDocument([{ kind: 'table', rows: [['이름', '값'], ['가\n나', '1']], aligns: ['left', 'right'], headerRow: true }], { images: new Map() });
    const table = doc.blocks[0] as DocxTable;
    expect(table.rows[0].cells[0]).toMatchObject({ fillColor: '#e7eef7', colSpan: 1, rowSpan: 1, mergedSkip: false });
    expect(table.rows[0].cells[0].paragraphs[0].runs[0].style.bold).toBe(true);
    expect(table.rows[1].cells[0].paragraphs.map((p) => p.runs[0].text)).toEqual(['가', '나']);
    expect(table.rows[1].cells[1].paragraphs[0].style.alignment).toBe('right');
  });

  it('writes list paragraphs with type and clamped level', () => {
    const doc = handoutToDocxDocument([{ kind: 'list', items: [{ text: 'a', level: 0, ordered: false }, { text: 'b', level: 99, ordered: true }, { text: 'c', level: -3, ordered: true }] }], { images: new Map() });
    const styles = doc.blocks.map((b) => (b as DocxParagraph).style);
    expect(styles.map((s) => [s.listType, s.listLevel])).toEqual([['bullet', 0], ['number', 6], ['number', 0]]);
  });

  it('skips missing or unusable images and never throws on hostile input', () => {
    const hostile = new Map<string, HandoutImage>([
      ['s1', { bytes: new Uint8Array(0), widthPx: 10, heightPx: 10 }],
      ['s2', { bytes: new Uint8Array([1]), widthPx: 0, heightPx: 10 }],
      ['s3', { bytes: new Uint8Array([1]), widthPx: Number.NaN, heightPx: 10 }],
    ]);
    const doc = build({}, hostile);
    expect(doc.blocks.some((b) => b.kind === 'paragraph' && b.runs.some((r) => r.image))).toBe(false);
    const odd = handoutToDocxDocument([{ kind: 'image', slideId: 's1', alt: '', widthFraction: Number.NaN }, { kind: 'pageBreak' }, { kind: 'pageBreak' }], { images });
    expect((odd.blocks[0] as DocxParagraph).runs[0].image!.widthHu).toBeGreaterThan(0);
    expect(odd.blocks).toHaveLength(1);
  });

  it('strips control characters and applies the font override', () => {
    const doc = handoutToDocxDocument([{ kind: 'heading', level: 2, text: 'a\u0000b​c' }, { kind: 'paragraph', text: '본문', tone: 'note' }], { images: new Map(), fontFamily: 'Noto Sans KR' });
    const [h, p] = doc.blocks as DocxParagraph[];
    expect(h.runs[0].text).toBe('abc');
    expect(h.runs[0].style.fontFamily).toBe('Noto Sans KR');
    expect(p.runs[0].style).toMatchObject({ italic: true, fontFamily: 'Noto Sans KR' });
  });

  it('returns an independent page setup copy', () => {
    const doc = handoutToDocxDocument([], { images: new Map() });
    doc.pageSetup.widthHu = 1;
    expect(handoutToDocxDocument([], { images: new Map() }).pageSetup.widthHu).toBe(59528);
    expect(doc.blocks).toEqual([]);
  });
});
