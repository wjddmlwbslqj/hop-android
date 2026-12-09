import { describe, expect, it, vi } from 'vitest';
import { fakeOutlineDoc, H1, H2, H3, para } from '../../test-support/fake-outline-doc';
import {
  cleanParagraphText, collectDocOutlineSource, collectDocOutlineSourceSync, createDocOutlineScanner,
  type DocOutlineEntry,
} from './doc-outline-source';

const kinds = (entries: readonly DocOutlineEntry[]) => entries.map((e) => `${e.kind === 'heading' ? `H${e.level}` : 'P'}:${e.text}`);

describe('collectDocOutlineSourceSync', () => {
  it('returns headings and non-empty paragraphs in document order', () => {
    const doc = fakeOutlineDoc([[
      para('2026 계획', H1),
      para(''),
      para('개요 문단입니다.'),
      para('시장 현황', H2),
      para('규모는 3.5조 원입니다.'),
      para('세부 항목', H3),
      para('   '),
      para('마지막 문단'),
    ]]);
    const source = collectDocOutlineSourceSync(doc);
    expect(kinds(source.entries)).toEqual([
      'H1:2026 계획', 'P:개요 문단입니다.', 'H2:시장 현황', 'P:규모는 3.5조 원입니다.', 'H3:세부 항목', 'P:마지막 문단',
    ]);
    expect(source.paragraphsTotal).toBe(8);
    expect(source.paragraphsScanned).toBe(8);
    expect(source.capped).toEqual({ paragraphs: false, chars: false, time: false, paragraphText: false });
    expect(source.cancelled).toBe(false);
  });

  it('keeps automatic headings flagged so the dialog can switch them off', () => {
    const doc = fakeOutlineDoc([[para('1.1 배경 설명'), para('본문입니다.'), para('굵은 줄', { bold: true, fontSize: 1100 })]]);
    const entries = collectDocOutlineSourceSync(doc).entries;
    expect(entries[0]).toMatchObject({ kind: 'heading', level: 2, auto: true });
    expect(entries[1]).toMatchObject({ kind: 'paragraph' });
    expect(entries[2]).toMatchObject({ kind: 'heading', level: 3, auto: true });
    const sized = collectDocOutlineSourceSync(fakeOutlineDoc([[para('큰 제목', H1)]])).entries[0];
    expect(sized).toMatchObject({ kind: 'heading', auto: false });
  });

  it('reads list flags and nesting from the engine and detects glyph bullets', () => {
    const doc = fakeOutlineDoc([[
      para('첫째 항목', { headType: 'Bullet', paraLevel: 0 }),
      para('둘째 항목', { headType: 'Number', paraLevel: 1 }),
      para('개요 항목', { headType: 'Outline', paraLevel: 99 }),
      para('• 글머리 문자'),
      para('그냥 문단', { headType: 'None', paraLevel: 3 }),
    ]]);
    expect(collectDocOutlineSourceSync(doc).entries).toEqual([
      { kind: 'paragraph', text: '첫째 항목', listed: true, level: 0 },
      { kind: 'paragraph', text: '둘째 항목', listed: true, level: 1 },
      { kind: 'paragraph', text: '개요 항목', listed: true, level: 8 },
      { kind: 'paragraph', text: '• 글머리 문자', listed: true, level: 0 },
      { kind: 'paragraph', text: '그냥 문단', listed: false, level: 0 },
    ]);
  });

  it('keeps bold list items as bullets instead of guessing them to be headings (doc-05)', () => {
    const doc = fakeOutlineDoc([[
      para('사과', { bold: true }),
      para('가격은 낮음', { bold: true, headType: 'Bullet', paraLevel: 0 }),
      para('수량 확인', { bold: true, headType: 'Number', paraLevel: 1 }),
      para('• 굵은 글머리', { bold: true }),
      para('- 굵은 대시', { bold: true }),
      para('개요 번호 제목', { bold: true, headType: 'Outline' }),
      para('크기로 정한 제목', { ...H2, headType: 'Bullet' }),
    ]]);
    expect(collectDocOutlineSourceSync(doc).entries).toEqual([
      { kind: 'heading', level: 3, text: '사과', auto: true },
      { kind: 'paragraph', text: '가격은 낮음', listed: true, level: 0 },
      { kind: 'paragraph', text: '수량 확인', listed: true, level: 1 },
      { kind: 'paragraph', text: '• 굵은 글머리', listed: true, level: 0 },
      { kind: 'paragraph', text: '- 굵은 대시', listed: true, level: 0 },
      { kind: 'heading', level: 3, text: '개요 번호 제목', auto: true },
      { kind: 'heading', level: 2, text: '크기로 정한 제목', auto: false },
    ]);
  });

  it('still reads bold lines as headings when the engine cannot describe paragraphs', () => {
    const doc = fakeOutlineDoc([[para('굵은 줄', { bold: true, headType: 'Bullet' })]]);
    doc.getParaPropertiesAt = () => {
      throw new Error('no paragraph properties');
    };
    expect(collectDocOutlineSourceSync(doc).entries).toEqual([{ kind: 'heading', level: 3, text: '굵은 줄', auto: true }]);
    delete doc.getParaPropertiesAt;
    expect(collectDocOutlineSourceSync(doc).entries).toEqual([{ kind: 'heading', level: 3, text: '굵은 줄', auto: true }]);
  });

  it('walks every section and treats an empty or missing document as empty', () => {
    const two = fakeOutlineDoc([[para('A', H1)], [para('B 본문')]]);
    expect(kinds(collectDocOutlineSourceSync(two).entries)).toEqual(['H1:A', 'P:B 본문']);
    const empty = fakeOutlineDoc([[]]);
    expect(collectDocOutlineSourceSync(empty)).toMatchObject({ entries: [], paragraphsTotal: 0 });
    expect(collectDocOutlineSourceSync({ ...two, pageCount: 0 })).toMatchObject({ entries: [], paragraphsTotal: 0 });
  });

  it('works through the `doc` indirection of the upstream bridge', () => {
    const raw = fakeOutlineDoc([[para('제목', H1), para('내용')]]);
    const bridge = { pageCount: 1, doc: raw, getParagraphCount: () => 0, getParagraphLength: () => 0, getTextRange: () => '' };
    expect(kinds(collectDocOutlineSourceSync(bridge).entries)).toEqual(['H1:제목', 'P:내용']);
  });

  it('survives an engine that throws for single paragraphs or for whole chunks', () => {
    const doc = fakeOutlineDoc([[para('좋은 문단'), para('깨진 문단'), para('또 다른 문단')]]);
    const original = doc.getTextRange.bind(doc);
    doc.getTextRange = (sec, p, start, count) => {
      if (p === 1) throw new Error('boom');
      return original(sec, p, start, count);
    };
    expect(kinds(collectDocOutlineSourceSync(doc).entries)).toEqual(['P:좋은 문단', 'P:또 다른 문단']);

    // a headings-detection failure on one paragraph keeps the heading next to it
    const mixed = fakeOutlineDoc([[para('큰 제목', H1), para('깨진 문단'), para('본문')]]);
    const read = mixed.getTextRange.bind(mixed);
    mixed.getTextRange = (sec, p, start, count) => {
      if (p === 1) throw new Error('boom');
      return read(sec, p, start, count);
    };
    expect(kinds(collectDocOutlineSourceSync(mixed).entries)).toEqual(['H1:큰 제목', 'P:본문']);

    const brokenProps = fakeOutlineDoc([[para('A'), para('B')]]);
    brokenProps.getParaPropertiesAt = () => { throw new Error('no props'); };
    brokenProps.getCharPropertiesAt = () => 'not json';
    expect(kinds(collectDocOutlineSourceSync(brokenProps).entries)).toEqual(['P:A', 'P:B']);

    const noCounts = fakeOutlineDoc([[para('A')]]);
    noCounts.getParagraphCount = () => { throw new Error('gone'); };
    expect(collectDocOutlineSourceSync(noCounts).entries).toEqual([]);
  });

  it('cleans control characters, zero-width characters and collapses whitespace', () => {
    expect(cleanParagraphText('가\u0000\u0007나​다￼라\t\n마  바')).toBe('가 나다 라 마 바');
    expect(cleanParagraphText('abc\ud83d')).toBe('abc');
    expect(cleanParagraphText('😀 이모지')).toBe('😀 이모지');
  });
});

describe('caps', () => {
  const big = (n: number) => fakeOutlineDoc([Array.from({ length: n }, (_v, i) => para(`문단 ${i + 1}번입니다.`))]);

  it('stops at the paragraph cap and reports it', () => {
    const source = collectDocOutlineSourceSync(big(1000), { maxParagraphs: 300, chunkSize: 100 });
    expect(source.entries).toHaveLength(300);
    expect(source.paragraphsScanned).toBe(300);
    expect(source.paragraphsTotal).toBe(1000);
    expect(source.capped.paragraphs).toBe(true);
  });

  it('does not report a cap when the document ends exactly at the limit', () => {
    const source = collectDocOutlineSourceSync(big(300), { maxParagraphs: 300, chunkSize: 100 });
    expect(source.capped.paragraphs).toBe(false);
    expect(source.entries).toHaveLength(300);
  });

  it('stops at the character budget without splitting a paragraph', () => {
    const source = collectDocOutlineSourceSync(big(100), { maxChars: 120, chunkSize: 10 });
    expect(source.capped.chars).toBe(true);
    expect(source.entries.length).toBeGreaterThan(0);
    expect(source.entries.length).toBeLessThan(100);
    const used = source.entries.reduce((sum, e) => sum + e.text.length, 0);
    expect(used).toBeLessThanOrEqual(120);
  });

  it('shortens very long paragraphs and says so', () => {
    const doc = fakeOutlineDoc([[para('가'.repeat(5000))]]);
    const source = collectDocOutlineSourceSync(doc, { maxParagraphChars: 200 });
    expect(source.entries[0].text).toHaveLength(200);
    expect(source.capped.paragraphText).toBe(true);
  });

  it('stops at the time budget', () => {
    let clock = 0;
    const source = collectDocOutlineSourceSync(big(1000), { chunkSize: 10, budgetMs: 100, now: () => (clock += 30) });
    expect(source.capped.time).toBe(true);
    expect(source.paragraphsScanned).toBeLessThan(1000);
  });

  it('clamps hostile options', () => {
    const source = collectDocOutlineSourceSync(big(20), { maxParagraphs: Number.NaN, chunkSize: -5, maxChars: Number.POSITIVE_INFINITY });
    expect(source.entries).toHaveLength(20);
  });
});

describe('collectDocOutlineSource (async, chunked)', () => {
  it('yields to the UI between slices and reports progress', async () => {
    const doc = fakeOutlineDoc([Array.from({ length: 1000 }, (_v, i) => para(`문단 ${i}`))]);
    let clock = 0;
    const yieldToUi = vi.fn(() => Promise.resolve());
    const progress: number[] = [];
    const source = await collectDocOutlineSource(doc, {
      chunkSize: 100, sliceMs: 5, now: () => (clock += 3), yieldToUi, onProgress: (p) => progress.push(p.scanned),
    });
    expect(source.entries).toHaveLength(1000);
    expect(yieldToUi).toHaveBeenCalled();
    expect(progress[0]).toBe(100);
    expect(progress[progress.length - 1]).toBe(1000);
  });

  it('can be cancelled mid-way and returns what was read so far', async () => {
    const doc = fakeOutlineDoc([Array.from({ length: 1000 }, (_v, i) => para(`문단 ${i}`))]);
    let chunks = 0;
    const source = await collectDocOutlineSource(doc, {
      chunkSize: 100, onProgress: () => { chunks += 1; }, isCancelled: () => chunks >= 3,
    });
    expect(source.cancelled).toBe(true);
    expect(source.paragraphsScanned).toBe(300);
  });

  it('does not yield for a small document', async () => {
    const yieldToUi = vi.fn(() => Promise.resolve());
    await collectDocOutlineSource(fakeOutlineDoc([[para('하나'), para('둘')]]), { yieldToUi });
    expect(yieldToUi).not.toHaveBeenCalled();
  });
});

describe('createDocOutlineScanner', () => {
  it('advances one chunk per step', () => {
    const doc = fakeOutlineDoc([Array.from({ length: 25 }, (_v, i) => para(`p${i}`))]);
    const scanner = createDocOutlineScanner(doc, { chunkSize: 10 });
    expect(scanner.step()).toBe(true);
    expect(scanner.progress()).toEqual({ scanned: 10, total: 25 });
    expect(scanner.step()).toBe(true);
    expect(scanner.step()).toBe(true);
    expect(scanner.progress().scanned).toBe(25);
    expect(scanner.step()).toBe(false);
    expect(scanner.step()).toBe(false);
  });
});
