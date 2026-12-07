import { beforeAll, describe, expect, it } from 'vitest';
import type { DocumentInfo } from '@/upstream/core';
import { hydrateDocxDocumentIntoWasm, type DocxWasmTarget } from '../../core/docx';
import { createBlankDocument, loadRhwp } from '../../test-support/real-rhwp';
import { parseMarkdownToDocxDoc } from '../../core/formats/markdown';
import { computeDocumentStats, type WordCountWasmLike } from './word-count-core';

describe('Word Count & Document Statistics', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('returns zeroes when no document is loaded', () => {
    const empty: WordCountWasmLike = {
      pageCount: 0,
      getParagraphCount: () => 0,
      getParagraphLength: () => 0,
      getTextRange: () => '',
    };
    expect(computeDocumentStats(empty)).toEqual({
      pages: 0,
      words: 0,
      charsWithSpaces: 0,
      charsWithoutSpaces: 0,
      paragraphs: 0,
      readingMinutes: 0,
    });
  });

  it('computes accurate pages, words, chars, paragraphs, and table text via real rhwp WASM', () => {
    const doc = createBlankDocument();
    const target: DocxWasmTarget = {
      fileName: 'stats.docx',
      doc: doc as unknown as DocxWasmTarget['doc'],
      createNewDocument() {
        doc.createBlankDocument();
        return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
      },
      getDocumentInfo() {
        return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
      },
    };
    const model = parseMarkdownToDocxDoc(
      '# Title Here\n\nAlpha beta gamma\n\n| Col1 | Col2 |\n| --- | --- |\n| One | Two |',
    );
    hydrateDocxDocumentIntoWasm(target, model, 'stats.docx');

    const stats = computeDocumentStats({
      pageCount: doc.pageCount(),
      doc: doc as unknown as WordCountWasmLike,
      getParagraphCount: (s) => doc.getParagraphCount(s),
      getParagraphLength: (s, p) => doc.getParagraphLength(s, p),
      getTextRange: (s, p, a, b) => doc.getTextRange(s, p, a, b),
    });

    expect(stats.pages).toBe(1);
    expect(stats.words).toBeGreaterThanOrEqual(9);
    expect(stats.charsWithSpaces).toBeGreaterThan(stats.charsWithoutSpaces);
    expect(stats.paragraphs).toBeGreaterThanOrEqual(3);
    expect(stats.readingMinutes).toBe(1);
  });
});
