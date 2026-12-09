/**
 * Real rhwp WASM round-trips for the two slide <-> document bridges built from pure code:
 *   1. a Word-style document (hydrated through the DOCX importer) -> headings -> deck draft -> deck
 *   2. a deck -> handout model -> DocxDocument -> hydrated into the engine (pictures, headings, text)
 */
import { beforeAll, describe, expect, it } from 'vitest';
import type { DocumentInfo } from '@/upstream/core';
import { hydrateDocxDocumentIntoWasm, type DocxWasmTarget } from '../../core/docx';
import { parseMarkdownToDocxDoc } from '../../core/formats/markdown';
import { extractDocumentHeadings, type HeadingsWasmLike } from '../../host/wordcraft/headings-core';
import { createBlankDocument, loadRhwp, makePng } from '../../test-support/real-rhwp';
import { createRealDocBridge, listPictures, paragraphTexts } from '../../test-support/real-doc-bridge';
import { sampleDeck } from '../test-support/deck-fixtures';
import {
  buildDeckDraftFromHeadings, buildHandoutModel, deckDraftToDeck, handoutToDocxDocument,
  type HandoutImage, type OutlineHeadingInput, type OutlineParagraphInput,
} from './index';

type Doc = ReturnType<typeof createBlankDocument>;

function targetOf(doc: Doc, fileName: string): DocxWasmTarget {
  return {
    fileName,
    doc: doc as unknown as DocxWasmTarget['doc'],
    createNewDocument() {
      doc.createBlankDocument();
      return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
    },
    getDocumentInfo() {
      return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
    },
  };
}

function headingsLike(doc: Doc): HeadingsWasmLike {
  return {
    pageCount: doc.pageCount(),
    doc: doc as unknown as HeadingsWasmLike,
    getParagraphCount: (s) => doc.getParagraphCount(s),
    getParagraphLength: (s, p) => doc.getParagraphLength(s, p),
    getTextRange: (s, p, a, b) => doc.getTextRange(s, p, a, b),
  };
}

describe('document -> deck (real engine)', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('turns a hydrated Korean document into a titled deck with nested bullets', () => {
    const doc = createBlankDocument();
    const md = [
      '# 2026 사업 계획',
      '',
      '## 시장 현황',
      '',
      '시장 규모는 3.5조 원입니다.',
      '',
      '## 추진 전략',
      '',
      '점유율을 확대합니다.',
      '',
      '## 일정',
      '',
      '분기별로 점검합니다.',
    ].join('\n');
    hydrateDocxDocumentIntoWasm(targetOf(doc, 'plan.docx'), parseMarkdownToDocxDoc(md), 'plan.docx');

    const found = extractDocumentHeadings(headingsLike(doc), { autoDetect: false });
    expect(found.map((h) => h.text)).toEqual(['2026 사업 계획', '시장 현황', '추진 전략', '일정']);

    const bridge = createRealDocBridge(doc as never);
    const texts = paragraphTexts(bridge);
    const headings: OutlineHeadingInput[] = found.map((h) => ({ level: h.level, text: h.text, index: h.paragraphIndex }));
    const paragraphs: OutlineParagraphInput[] = [];
    texts.forEach((text, paragraphIndex) => {
      if (!text.trim() || found.some((h) => h.paragraphIndex === paragraphIndex)) return;
      const owner = found.filter((h) => h.paragraphIndex < paragraphIndex).length - 1;
      paragraphs.push({ text, headingIndex: owner });
    });
    expect(paragraphs.map((p) => p.text)).toEqual(['시장 규모는 3.5조 원입니다.', '점유율을 확대합니다.', '분기별로 점검합니다.']);

    const draft = buildDeckDraftFromHeadings(headings, paragraphs, { title: '2026 사업 계획' });
    const deck = deckDraftToDeck(draft, { lang: 'ko', themeId: 'clean', fileName: 'plan.pptx' });
    expect(deck.slides.length).toBeGreaterThanOrEqual(3);
    const titles = deck.slides.map((s) => s.title);
    expect(titles).toContain('시장 현황');
    expect(titles).toContain('추진 전략');
    expect(titles).toContain('일정');
    const market = deck.slides.find((s) => s.title === '시장 현황')!;
    const body = market.elements.flatMap((e) => (e.kind === 'text' ? e.paragraphs.map((p) => p.runs.map((r) => r.text).join('')) : []));
    expect(body.join('\n')).toContain('시장 규모는 3.5조 원입니다.');
  });
});

describe('deck -> handout document (real engine)', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('hydrates the handout into the engine with one picture per slide and the slide headings', () => {
    const deck = sampleDeck();
    const labels = { notes: '메모', slide: (i: number) => `슬라이드 ${i}` };
    const blocks = buildHandoutModel(deck, { labels, includeNotes: true, includeThumbnails: true });
    const thumb: HandoutImage = { bytes: makePng(16, 9), widthPx: 16, heightPx: 9, ext: 'png' };
    const images = new Map(deck.slides.map((s) => [s.id, thumb] as const));
    const docx = handoutToDocxDocument(blocks, { images });

    const doc = createBlankDocument();
    hydrateDocxDocumentIntoWasm(targetOf(doc, 'handout.docx'), docx, 'handout.docx');
    const bridge = createRealDocBridge(doc as never);

    expect(listPictures(bridge)).toHaveLength(deck.slides.length);
    const all = paragraphTexts(bridge).join('\n');
    expect(all).toContain('1. 2026 사업 계획');
    expect(all).toContain('핵심은 점유율 확대입니다.');
    expect(doc.pageCount()).toBeGreaterThanOrEqual(deck.slides.length);
  });

  it('keeps the document valid when thumbnails are missing', () => {
    const deck = sampleDeck();
    const labels = { notes: '메모', slide: (i: number) => `슬라이드 ${i}` };
    const blocks = buildHandoutModel(deck, { labels, includeNotes: false, includeThumbnails: true });
    const docx = handoutToDocxDocument(blocks, { images: new Map() });
    const doc = createBlankDocument();
    hydrateDocxDocumentIntoWasm(targetOf(doc, 'empty.docx'), docx, 'empty.docx');
    const bridge = createRealDocBridge(doc as never);
    expect(listPictures(bridge)).toHaveLength(0);
    expect(paragraphTexts(bridge).join('\n')).toContain('2026 사업 계획');
  });
});
