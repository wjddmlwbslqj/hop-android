import { beforeAll, describe, expect, it } from 'vitest';
import type { DocumentInfo } from '@/upstream/core';
import { hydrateDocxDocumentIntoWasm, type DocxWasmTarget } from '../../core/docx';
import { parseMarkdownToDocxDoc } from '../../core/formats/markdown';
import { createBlankDocument, loadRhwp } from '../../test-support/real-rhwp';
import {
  extractDocumentHeadings,
  hasChildHeading,
  visibleHeadingIndices,
  type HeadingsWasmLike,
} from './headings-core';

describe('Headings Outline & Auto-Detection', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('extracts styled headings and auto-detected numbered sections cleanly', () => {
    const doc = createBlankDocument();
    const target: DocxWasmTarget = {
      fileName: 'outline.docx',
      doc: doc as unknown as DocxWasmTarget['doc'],
      createNewDocument() {
        doc.createBlankDocument();
        return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
      },
      getDocumentInfo() {
        return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
      },
    };

    const md = [
      '# Chapter One',
      '',
      'Normal sentence ending with period.',
      '',
      '## Subsection A',
      '',
      '1.1 Auto Detected Point',
    ].join('\n');
    hydrateDocxDocumentIntoWasm(target, parseMarkdownToDocxDoc(md), 'outline.docx');

    const wasmLike: HeadingsWasmLike = {
      pageCount: doc.pageCount(),
      doc: doc as unknown as HeadingsWasmLike,
      getParagraphCount: (s) => doc.getParagraphCount(s),
      getParagraphLength: (s, p) => doc.getParagraphLength(s, p),
      getTextRange: (s, p, a, b) => doc.getTextRange(s, p, a, b),
    };

    const withAuto = extractDocumentHeadings(wasmLike, { autoDetect: true });
    expect(withAuto.map((h) => h.text)).toEqual([
      'Chapter One',
      'Subsection A',
      '1.1 Auto Detected Point',
    ]);
    expect(withAuto[0].level).toBe(1);
    expect(withAuto[1].level).toBe(2);
    expect(withAuto[2].autoDetected).toBe(true);

    const withoutAuto = extractDocumentHeadings(wasmLike, { autoDetect: false });
    expect(withoutAuto.map((h) => h.text)).toEqual(['Chapter One', 'Subsection A']);
  });

  it('tracks child visibility when parent headings are collapsed', () => {
    const sample = [
      { id: '0:0', sectionIndex: 0, paragraphIndex: 0, level: 1 as const, text: 'Root', autoDetected: false },
      { id: '0:1', sectionIndex: 0, paragraphIndex: 1, level: 2 as const, text: 'Child', autoDetected: false },
      { id: '0:2', sectionIndex: 0, paragraphIndex: 2, level: 3 as const, text: 'Leaf', autoDetected: false },
      { id: '0:3', sectionIndex: 0, paragraphIndex: 3, level: 1 as const, text: 'Sibling', autoDetected: false },
    ];
    expect(hasChildHeading(sample, 0)).toBe(true);
    expect(hasChildHeading(sample, 2)).toBe(false);
    expect(visibleHeadingIndices(sample, new Set(['0:0']))).toEqual([0, 3]);
    expect(visibleHeadingIndices(sample, new Set(['0:1']))).toEqual([0, 1, 3]);
  });
});
