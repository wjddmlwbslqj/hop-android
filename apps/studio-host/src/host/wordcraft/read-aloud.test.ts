import { describe, expect, it } from 'vitest';
import { extractDocumentSentences, type ReadAloudWasmLike } from './read-aloud-core';

describe('Read Aloud sentence extraction', () => {
  it('splits paragraphs cleanly across English and Korean sentence punctuation', () => {
    const paragraphs = [
      'First sentence! Second sentence? Third part.',
      '안녕하세요. 반갑습니다!',
      '',
      '마지막 문장',
    ];
    const mockWasm: ReadAloudWasmLike = {
      pageCount: 1,
      getParagraphCount: () => paragraphs.length,
      getParagraphLength: (_s, p) => paragraphs[p].length,
      getTextRange: (_s, p, a, b) => paragraphs[p].slice(a, a + b),
    };

    const result = extractDocumentSentences(mockWasm);
    expect(result.map((s) => ({ p: s.paragraphIndex, t: s.text }))).toEqual([
      { p: 0, t: 'First sentence!' },
      { p: 0, t: 'Second sentence?' },
      { p: 0, t: 'Third part.' },
      { p: 1, t: '안녕하세요.' },
      { p: 1, t: '반갑습니다!' },
      { p: 3, t: '마지막 문장' },
    ]);
  });
});
