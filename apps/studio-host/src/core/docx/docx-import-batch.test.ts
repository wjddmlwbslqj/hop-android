/**
 * wire-10: a DOCX with thousands of paragraphs must not re-lay-out the whole section after every command.
 * These tests drive the importer against a recording fake of the engine document, so they are exact about how
 * many `applyParaFormat` calls are made and where the batch window starts and ends.
 */
import { describe, expect, it } from 'vitest';
import type { DocumentInfo } from '@/upstream/core';
import { DEFAULT_DOCX_PAGE_SETUP, type DocxDocument, type DocxParagraph } from './docx-model';
import { hydrateDocxDocumentIntoWasm, type DocxWasmNativeDoc, type DocxWasmTarget } from './docx-import';

type Call = [name: string, ...args: unknown[]];

function fakeNativeDoc(options: { batch?: boolean; failOnText?: string } = {}): { doc: DocxWasmNativeDoc; calls: Call[] } {
  const calls: Call[] = [];
  let paragraphs = 1;
  const record =
    <A extends unknown[]>(name: string, result = '{"ok":true}') =>
    (...args: A) => {
      calls.push([name, ...args]);
      return result;
    };
  const doc = {
    setFileName: (...a: unknown[]) => void calls.push(['setFileName', ...a]),
    setPageDef: record('setPageDef'),
    getParagraphCount: () => paragraphs,
    getParagraphLength: () => 0,
    insertParagraph: (...a: unknown[]) => {
      calls.push(['insertParagraph', ...a]);
      paragraphs += 1;
      return '{"ok":true}';
    },
    insertPageBreak: record('insertPageBreak'),
    insertText: (_s: number, _p: number, _o: number, text: string) => {
      if (text === options.failOnText) throw new Error('engine rejected the text');
      calls.push(['insertText', text]);
      return '{"ok":true}';
    },
    applyParaFormat: record('applyParaFormat'),
    applyCharFormat: record('applyCharFormat'),
  } as unknown as DocxWasmNativeDoc & Record<string, unknown>;
  if (options.batch !== false) {
    doc.beginBatch = record('beginBatch');
    doc.endBatch = record('endBatch');
  }
  return { doc, calls };
}

function targetFor(doc: DocxWasmNativeDoc): DocxWasmTarget {
  return {
    doc,
    createNewDocument: () => ({}) as DocumentInfo,
    getDocumentInfo: () => ({}) as DocumentInfo,
  };
}

const plain = (text: string, style: DocxParagraph['style'] = {}): DocxParagraph => ({
  kind: 'paragraph',
  style,
  runs: [{ text, style: {} }],
});

const docOf = (...blocks: DocxParagraph[]): DocxDocument => ({ pageSetup: DEFAULT_DOCX_PAGE_SETUP, blocks });

const names = (calls: readonly Call[]) => calls.map((c) => c[0]);

describe('wire-10 DOCX import cost', () => {
  it('opens one batch around the whole import and closes it once', () => {
    const { doc, calls } = fakeNativeDoc();
    hydrateDocxDocumentIntoWasm(targetFor(doc), docOf(plain('a'), plain('b'), plain('c')), 'x.docx');
    const order = names(calls);
    expect(order.filter((n) => n === 'beginBatch')).toHaveLength(1);
    expect(order.filter((n) => n === 'endBatch')).toHaveLength(1);
    expect(order.indexOf('beginBatch')).toBeLessThan(order.indexOf('insertText'));
    expect(order.lastIndexOf('endBatch')).toBeGreaterThan(order.lastIndexOf('insertText'));
  });

  it('closes the batch when the engine throws half way, so the document is not left unpaginated', () => {
    const { doc, calls } = fakeNativeDoc({ failOnText: 'boom' });
    expect(() =>
      hydrateDocxDocumentIntoWasm(targetFor(doc), docOf(plain('a'), plain('boom'), plain('c')), 'x.docx'),
    ).toThrow('engine rejected the text');
    expect(names(calls).at(-1)).toBe('endBatch');
  });

  it('still imports on an engine without batch support', () => {
    const { doc, calls } = fakeNativeDoc({ batch: false });
    hydrateDocxDocumentIntoWasm(targetFor(doc), docOf(plain('a'), plain('b')), 'x.docx');
    expect(names(calls)).not.toContain('beginBatch');
    expect(calls.filter((c) => c[0] === 'insertText').map((c) => c[1])).toEqual(['a', 'b']);
  });

  it('does not re-apply a paragraph shape the new paragraph already inherits', () => {
    const { doc, calls } = fakeNativeDoc();
    const many = Array.from({ length: 200 }, (_v, i) => plain(`line ${i}`));
    hydrateDocxDocumentIntoWasm(targetFor(doc), docOf(...many), 'x.docx');
    // The first paragraph sets the shape; the 199 split-off paragraphs inherit it.
    expect(names(calls).filter((n) => n === 'applyParaFormat')).toHaveLength(1);
  });

  it('applies the shape again exactly where it changes, and after a page break', () => {
    const { doc, calls } = fakeNativeDoc();
    const center = { alignment: 'center' as const };
    hydrateDocxDocumentIntoWasm(
      targetFor(doc),
      docOf(
        plain('a'),
        plain('b'),
        plain('c', center),
        plain('d', center),
        plain('e'),
        plain('f', { pageBreakBefore: true }),
        plain('g', { pageBreakBefore: true }),
      ),
      'x.docx',
    );
    const shapes = calls.filter((c) => c[0] === 'applyParaFormat').map((c) => c[3] as string);
    // a (new), c (center), e (back to plain), f and g (after a page break the paragraph does not inherit)
    expect(shapes).toHaveLength(5);
    expect(shapes[1]).toContain('"center"');
    expect(shapes[2]).not.toContain('"center"');
    expect(shapes[3]).toBe(shapes[0]);
    expect(shapes[4]).toBe(shapes[0]);
  });
});
