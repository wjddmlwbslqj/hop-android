import { beforeAll, describe, expect, it } from 'vitest';
import type { HwpDocument } from '@wasm/rhwp.js';
import {
  addBlankPageAfter,
  deletePage,
  duplicatePage,
  movePage,
  PageOperationError,
} from './page-operations';
import {
  controlsOf,
  hardPagedDocument,
  initRhwpForTests,
  pageLines,
} from './page-test-documents';

const A = ['A1 first', 'A2 second'];
const B = ['B1 page2', 'B2 page2'];
const C = ['C1 page3', 'C2 page3'];

function threePages(): HwpDocument {
  return hardPagedDocument([A, B, C]);
}

function expectSectionHeadIntact(doc: HwpDocument): void {
  const sectionControls = controlsOf(doc, ['secd', 'cold', 'head', 'foot']);
  expect(sectionControls.filter((control) => control.ctrlId === 'secd')).toHaveLength(1);
  expect(sectionControls.every((control) => control.para === 0)).toBe(true);
}

beforeAll(async () => {
  await initRhwpForTests();
});

describe('addBlankPageAfter', () => {
  it.each([
    [0, [A, [], B, C]],
    [1, [A, B, [], C]],
    [2, [A, B, C, []]],
  ])('adds an empty page after page %i', (page, expected) => {
    const doc = threePages();
    const focus = addBlankPageAfter(doc, page);
    expect(pageLines(doc)).toEqual(expected);
    expect(JSON.parse(doc.getPageOfPosition(focus.section, focus.para)).page).toBe(page + 1);
    expectSectionHeadIntact(doc);
  });
});

describe('duplicatePage', () => {
  it.each([
    [0, [A, A, B, C]],
    [1, [A, B, B, C]],
    [2, [A, B, C, C]],
  ])('inserts a copy of page %i right after it', (page, expected) => {
    const doc = threePages();
    const focus = duplicatePage(doc, page);
    expect(pageLines(doc)).toEqual(expected);
    expect(JSON.parse(doc.getPageOfPosition(focus.section, focus.para)).page).toBe(page + 1);
    expectSectionHeadIntact(doc);
  });

  it('keeps header controls on paragraph 0 when duplicating the first page', () => {
    const doc = threePages();
    doc.createHeaderFooter(0, true, 0);
    doc.insertTextInHeaderFooter(0, true, 0, 0, 0, 'HEADER');
    duplicatePage(doc, 0);
    expect(controlsOf(doc, ['head'])).toEqual([expect.objectContaining({ para: 0 })]);
    expect(pageLines(doc).map((lines) => lines.filter((line) => line !== 'HEADER'))).toEqual([A, A, B, C]);
  });
});

describe('deletePage', () => {
  it.each([
    [0, [B, C], 0],
    [1, [A, C], 1],
    [2, [A, B], 1],
  ])('deletes page %i', (page, expected, focusPage) => {
    const doc = threePages();
    const focus = deletePage(doc, page);
    expect(pageLines(doc)).toEqual(expected);
    expect(JSON.parse(doc.getPageOfPosition(focus.section, focus.para)).page).toBe(focusPage);
    expectSectionHeadIntact(doc);
  });

  it('refuses to delete the only page of a section', () => {
    const doc = hardPagedDocument([A]);
    expect(() => deletePage(doc, 0)).toThrow(PageOperationError);
    expect(pageLines(doc)).toEqual([A]);
  });
});

describe('movePage', () => {
  it.each([
    ['last to first', 2, 0, [C, A, B]],
    ['first to last', 0, 2, [B, C, A]],
    ['middle up', 1, 0, [B, A, C]],
    ['middle down', 1, 2, [A, C, B]],
    ['first down one', 0, 1, [B, A, C]],
    ['last up one', 2, 1, [A, C, B]],
  ])('moves %s', (_label, from, to, expected) => {
    const doc = threePages();
    const focus = movePage(doc, from, to);
    expect(pageLines(doc)).toEqual(expected);
    expect(JSON.parse(doc.getPageOfPosition(focus.section, focus.para)).page).toBe(to);
    expectSectionHeadIntact(doc);
  });

  it('keeps the section definition and header on paragraph 0 when the first page moves', () => {
    const doc = threePages();
    doc.createHeaderFooter(0, true, 0);
    movePage(doc, 0, 2);
    movePage(doc, 1, 0);
    expectSectionHeadIntact(doc);
    expect(controlsOf(doc, ['head'])).toHaveLength(1);
    expect(pageLines(doc)).toEqual([C, B, A]);
  });

  it('restores the paragraph shape of a page moved to the front', () => {
    const doc = hardPagedDocument([A, ['B1 centered', 'B2'], C]);
    doc.applyParaFormat(0, 2, JSON.stringify({ alignment: 'center' }));
    const centeredShape = JSON.parse(doc.getParaPropertiesAt(0, 2)).paraShapeId;
    movePage(doc, 1, 0);
    expect(JSON.parse(doc.getParaPropertiesAt(0, 0)).paraShapeId).toBe(centeredShape);
    expect(JSON.parse(doc.getParaPropertiesAt(0, 0)).alignment).toBe('center');
  });

  it('rejects moves across sections without changing the document', () => {
    const doc = threePages();
    doc.splitSection(0, 4, 0);
    const before = pageLines(doc);
    const lastPage = doc.pageCount() - 1;
    expect(() => movePage(doc, 0, lastPage)).toThrow(
      expect.objectContaining({ reason: 'cross-section' }),
    );
    expect(pageLines(doc)).toEqual(before);
  });
});
