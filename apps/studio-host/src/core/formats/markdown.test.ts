import { beforeAll, describe, expect, it } from 'vitest';
import type { DocumentInfo } from '@/upstream/core';
import { createBlankDocument, loadRhwp } from '../../test-support/real-rhwp';
import { hydrateDocxDocumentIntoWasm, type DocxExportWasm, type DocxWasmTarget } from '../docx';
import {
  exportWasmToMarkdown,
  isMarkdownOrTextFileName,
  parseMarkdownToDocxDoc,
} from './markdown';

function makeDocxTarget(doc: ReturnType<typeof createBlankDocument>) {
  return {
    fileName: 'note.md',
    doc: doc as unknown as DocxWasmTarget['doc'],
    createNewDocument() {
      doc.createBlankDocument();
      return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
    },
    getDocumentInfo() {
      return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
    },
    get pageCount() {
      return doc.pageCount();
    },
  };
}

describe('Markdown and plain text format codec', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('recognizes .md, .markdown, and .txt extensions', () => {
    expect(isMarkdownOrTextFileName('notes.md')).toBe(true);
    expect(isMarkdownOrTextFileName('README.MARKDOWN')).toBe(true);
    expect(isMarkdownOrTextFileName('draft.txt?raw=1')).toBe(true);
    expect(isMarkdownOrTextFileName('report.docx')).toBe(false);
    expect(isMarkdownOrTextFileName('doc.hwp')).toBe(false);
  });

  it('parses headings, inline formatting, lists, and tables from Markdown', () => {
    const md = [
      '# Project Spec',
      '',
      'Summary with **bold**, *italic*, and ~~old~~ text.',
      '',
      '- First item',
      '- Second item',
      '',
      '| Name | Role |',
      '| --- | --- |',
      '| Kim | Engineer |',
    ].join('\n');

    const doc = parseMarkdownToDocxDoc(md);
    expect(doc.blocks.length).toBeGreaterThanOrEqual(5);
    expect(doc.blocks[0]).toMatchObject({ kind: 'paragraph' });
    const firstPara = doc.blocks[0];
    if (firstPara.kind === 'paragraph') {
      expect(firstPara.runs[0].text).toBe('Project Spec');
      expect(firstPara.runs[0].style.bold).toBe(true);
      expect(firstPara.runs[0].style.fontSizeHu).toBe(2000);
    }

    const tableBlock = doc.blocks.find((b) => b.kind === 'table');
    expect(tableBlock).toBeDefined();
    if (tableBlock?.kind === 'table') {
      expect(tableBlock.rows.length).toBe(2);
      expect(tableBlock.rows[0].cells[0].paragraphs[0].runs[0].text).toBe('Name');
      expect(tableBlock.rows[1].cells[1].paragraphs[0].runs[0].text).toBe('Engineer');
    }
  });

  it('round-trips Markdown through real rhwp WASM cleanly', () => {
    const doc = createBlankDocument();
    const target = makeDocxTarget(doc);
    const md = '# Title Line\n\nBody paragraph\n\n| ColA | ColB |\n| --- | --- |\n| V1 | V2 |';
    const docModel = parseMarkdownToDocxDoc(md);
    const info = hydrateDocxDocumentIntoWasm(target, docModel, 'note.md');
    expect(info.pageCount).toBeGreaterThanOrEqual(1);

    const exported = exportWasmToMarkdown(target as unknown as DocxExportWasm);
    expect(exported).toContain('# Title Line');
    expect(exported).toContain('Body paragraph');
    expect(exported).toContain('| ColA | ColB |');
    expect(exported).toContain('| V1 | V2 |');
  });
});
