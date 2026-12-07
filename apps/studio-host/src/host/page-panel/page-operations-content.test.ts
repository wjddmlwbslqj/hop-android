import { beforeAll, describe, expect, it } from 'vitest';
import type { HwpDocument } from '@wasm/rhwp.js';
import { deletePage, duplicatePage, movePage } from './page-operations';
import type { PageEngine } from './page-engine';
import {
  controlsOf,
  hardPagedDocument,
  initRhwpForTests,
  overflowDocument,
  pageLines,
  pageText,
  tableDocument,
} from './page-test-documents';

beforeAll(async () => {
  await initRhwpForTests();
});

function allPageTexts(doc: HwpDocument): string[] {
  return Array.from({ length: doc.pageCount() }, (_, page) => pageText(doc, page));
}

function expectSectionHeadIntact(doc: HwpDocument): void {
  const controls = controlsOf(doc, ['secd', 'cold']);
  expect(controls).toHaveLength(2);
  expect(controls.every((control) => control.para === 0)).toBe(true);
}

describe('pages with soft (overflow) boundaries', () => {
  it('normalizes a mid-paragraph boundary before duplicating a page', () => {
    const doc = overflowDocument();
    const before = allPageTexts(doc);
    expect(before.length).toBeGreaterThanOrEqual(3);
    expect(JSON.parse(doc.getPageCaretStarts())[1].pos).toBeGreaterThan(0);

    duplicatePage(doc, 1);

    expect(allPageTexts(doc)).toEqual([before[0], before[1], before[1], ...before.slice(2)]);
    expectSectionHeadIntact(doc);
  });

  it('deletes exactly one soft page', () => {
    const doc = overflowDocument();
    const before = allPageTexts(doc);
    deletePage(doc, 1);
    expect(allPageTexts(doc)).toEqual([before[0], ...before.slice(2)]);
  });

  it('moves a soft page to the front', () => {
    const doc = overflowDocument();
    const before = allPageTexts(doc);
    movePage(doc, 1, 0);
    expect(allPageTexts(doc)).toEqual([before[1], before[0], ...before.slice(2)]);
    expectSectionHeadIntact(doc);
  });
});

describe('pages containing a table', () => {
  function tablePages(doc: HwpDocument): number[] {
    return controlsOf(doc, ['tbl']).map((table) => JSON.parse(doc.getPageOfPosition(0, table.para)).page);
  }

  it('duplicates the table with its page', () => {
    const doc = tableDocument();
    expect(tablePages(doc)).toEqual([0]);
    duplicatePage(doc, 0);
    expect(doc.pageCount()).toBe(3);
    expect(tablePages(doc)).toEqual([0, 1]);
    expect(pageLines(doc)[2]).toEqual(['Y1 next']);
    expectSectionHeadIntact(doc);
  });

  it('moves the table page behind the text page', () => {
    const doc = tableDocument();
    movePage(doc, 0, 1);
    expect(pageLines(doc)[0]).toEqual(['Y1 next']);
    expect(tablePages(doc)).toEqual([1]);
    expectSectionHeadIntact(doc);
  });
});

describe('clipboard fallback', () => {
  /** Simulates content that the strict template repeat refuses. */
  function withoutTemplateRepeat(doc: HwpDocument): PageEngine {
    return new Proxy(doc, {
      get(target, property) {
        if (property === 'applyTemplateOperation') {
          return () => { throw new Error('paragraph block unsupported'); };
        }
        const value = Reflect.get(target, property, target) as unknown;
        return typeof value === 'function' ? value.bind(target) : value;
      },
    }) as unknown as PageEngine;
  }

  it('duplicates through the internal clipboard and clears it afterwards', () => {
    const doc = hardPagedDocument([['A1'], ['B1 centered', 'B2'], ['C1']]);
    doc.applyParaFormat(0, 1, JSON.stringify({ alignment: 'center' }));
    duplicatePage(withoutTemplateRepeat(doc), 1);
    expect(pageLines(doc)).toEqual([['A1'], ['B1 centered', 'B2'], ['B1 centered', 'B2'], ['C1']]);
    expect(JSON.parse(doc.getParaPropertiesAt(0, 3)).alignment).toBe('center');
    expect(doc.hasInternalClipboard()).toBe(false);
  });

  it('moves the first page through the internal clipboard', () => {
    const doc = hardPagedDocument([['A1'], ['B1'], ['C1']]);
    movePage(withoutTemplateRepeat(doc), 0, 2);
    expect(pageLines(doc)).toEqual([['B1'], ['C1'], ['A1']]);
    expectSectionHeadIntact(doc);
  });
});
