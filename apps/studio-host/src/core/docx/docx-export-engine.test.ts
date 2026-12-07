import { beforeAll, describe, expect, it } from 'vitest';
import { convertHwpxToDocx } from './index';
import { TINY_PNG } from './test-support/docx-fixture';
import {
  allDescendants, attrs, bodyParagraphs, childElements, firstChild, paragraphText, propertyValues, runWithText,
} from './test-support/docx-query';
import { DocxPackageView, validateDocx } from './test-support/docx-validator';
import { HwpDocument, initRhwpEngine, json } from './test-support/wasm-engine';

beforeAll(initRhwpEngine);

const format = (value: Record<string, unknown>): string => JSON.stringify(value);

/** Body formatting, a merged/shaded table, a floating picture, a page break, header/footer with page fields and a list. */
function authorRichDocument(): HwpDocument {
  const doc = HwpDocument.createEmpty();
  doc.createBlankDocument();
  doc.insertText(0, 0, 0, '  Hello 세계 bold italic\tTab');
  doc.applyCharFormat(0, 0, 8, 10, format({ bold: true, textColor: '#ff0000', fontSize: 1400 }));
  doc.applyCharFormat(0, 0, 11, 15, format({ bold: true }));
  doc.applyCharFormat(0, 0, 16, 22, format({ italic: true, underline: true, shadeColor: '#ffff00' }));
  doc.applyParaFormat(0, 0, format({ alignment: 'center', lineSpacing: 150 }));
  doc.splitParagraph(0, 0, 28);
  doc.insertText(0, 1, 0, 'Second sup sub strike');
  doc.applyCharFormat(0, 1, 7, 10, format({ superscript: true }));
  doc.applyCharFormat(0, 1, 11, 14, format({ subscript: true }));
  doc.applyCharFormat(0, 1, 15, 21, format({ strikethrough: true }));
  doc.applyParaFormat(0, 1, format({ alignment: 'left' }));
  const numbering = doc.createNumbering(format({ levelFormats: ['^1.', '^2)'], numberFormats: [0, 8], startNumber: 1 }));
  doc.applyParaFormat(0, 1, format({ headType: 'Number', numberingId: numbering, paraLevel: 0 }));
  doc.splitParagraph(0, 1, 21);
  doc.createTable(0, 2, 0, 3, 3);
  const tablePara = json<Array<{ ctrlId: string; para: number }>>(doc.getControls()).find((control) => control.ctrlId === 'tbl')!.para;
  doc.insertTextInCell(0, tablePara, 0, 0, 0, 0, 'A1');
  doc.insertTextInCell(0, tablePara, 0, 4, 0, 0, 'B2');
  doc.mergeTableCells(0, tablePara, 0, 0, 1, 0, 2);
  doc.mergeTableCells(0, tablePara, 0, 1, 0, 2, 0);
  doc.setCellProperties(0, tablePara, 0, 0, format({ fillType: 'solid', fillColor: '#ddeeff', verticalAlign: 1 }));
  const last = doc.getParagraphCount(0) - 1;
  doc.insertText(0, last, 0, 'After table');
  doc.insertPicture(0, last, 5, '', TINY_PNG, 7200, 3600, 2, 1, 'png', '');
  doc.insertPageBreak(0, last, 0);
  doc.createHeaderFooter(0, true, 0);
  doc.insertTextInHeaderFooter(0, true, 0, 0, 0, 'Header 머리말');
  doc.createHeaderFooter(0, false, 0);
  doc.insertTextInHeaderFooter(0, false, 0, 0, 0, 'Page ');
  doc.insertFieldInHf(0, false, 0, 0, 5, 1);
  return doc;
}

function exportDocx(doc: HwpDocument): { view: DocxPackageView; warnings: string[]; bytes: Uint8Array } {
  const { bytes, warnings } = convertHwpxToDocx(doc.exportHwpx());
  return { view: new DocxPackageView(bytes), warnings, bytes };
}

describe('convertHwpxToDocx on engine-authored documents', () => {
  it('writes every required package part', () => {
    const { view, warnings, bytes } = exportDocx(authorRichDocument());
    expect(warnings).toEqual([]);
    for (const part of [
      '[Content_Types].xml', '_rels/.rels', 'word/document.xml', 'word/_rels/document.xml.rels', 'word/styles.xml',
      'word/settings.xml', 'word/numbering.xml', 'word/header1.xml', 'word/footer1.xml', 'word/media/image1.png',
      'docProps/core.xml', 'docProps/app.xml',
    ]) expect(view.has(part), part).toBe(true);
    expect(validateDocx(bytes)).toEqual([]);
  });

  it('keeps text, tabs and run formatting', () => {
    const document = exportDocx(authorRichDocument()).view.xml('word/document.xml');
    const [first, second] = bodyParagraphs(document);
    expect(paragraphText(first)).toBe('  Hello 세계 bold italic\tTab');
    expect(attrs(childElements(runWithText(first, '  Hello '), 'w:t')[0])['xml:space']).toBe('preserve');
    expect(propertyValues(firstChild(runWithText(first, '세계'), 'w:rPr'))).toMatchObject({ 'w:b': '', 'w:color': 'FF0000', 'w:sz': '28' });
    expect(propertyValues(firstChild(runWithText(first, 'italic'), 'w:rPr'))).toMatchObject({ 'w:i': '', 'w:highlight': 'yellow', 'w:u': 'single' });
    expect(propertyValues(firstChild(first, 'w:pPr'))).toMatchObject({ 'w:jc': 'center' });
    expect(attrs(firstChild(firstChild(first, 'w:pPr'), 'w:spacing'))).toMatchObject({ 'w:line': '360', 'w:lineRule': 'auto' });
    expect(paragraphText(second)).toBe('Second sup sub strike');
    expect(propertyValues(firstChild(runWithText(second, 'sup'), 'w:rPr'))).toEqual({ 'w:vertAlign': 'superscript' });
    expect(propertyValues(firstChild(runWithText(second, 'sub'), 'w:rPr'))).toEqual({ 'w:vertAlign': 'subscript' });
    expect(propertyValues(firstChild(runWithText(second, 'strike'), 'w:rPr'))).toEqual({ 'w:strike': '' });
    const fonts = attrs(allDescendants(exportDocx(authorRichDocument()).view.xml('word/styles.xml'), 'w:rFonts')[0]);
    expect(fonts['w:eastAsia']).toBeTruthy();
    expect(fonts['w:ascii']).toBeTruthy();
  });

  it('writes the list as numbering.xml levels referenced by numPr', () => {
    const { view } = exportDocx(authorRichDocument());
    const second = bodyParagraphs(view.xml('word/document.xml'))[1];
    const numPr = firstChild(firstChild(second, 'w:pPr'), 'w:numPr');
    expect(propertyValues(numPr)).toEqual({ 'w:ilvl': '0', 'w:numId': '1' });
    const levels = allDescendants(view.xml('word/numbering.xml'), 'w:lvl');
    expect(levels).toHaveLength(9);
    expect(propertyValues(levels[0])).toMatchObject({ 'w:numFmt': 'decimal', 'w:lvlText': '%1.', 'w:start': '1' });
    expect(propertyValues(levels[1])).toMatchObject({ 'w:numFmt': 'ganada', 'w:lvlText': '%2)' });
  });

  it('writes the table grid, merges, shading and alignment', () => {
    const document = exportDocx(authorRichDocument()).view.xml('word/document.xml');
    const [table] = allDescendants(document, 'w:tbl');
    expect(allDescendants(table, 'w:gridCol').map((col) => attrs(col)['w:w'])).toEqual(['2797', '2797', '2797']);
    const rows = childElements(table, 'w:tr');
    const tcPr = (row: number, cell: number) => propertyValues(firstChild(childElements(rows[row], 'w:tc')[cell], 'w:tcPr'));
    expect(childElements(rows[0], 'w:tc')).toHaveLength(2);
    expect(tcPr(0, 0)).toMatchObject({ 'w:shd': 'clear', 'w:vAlign': 'center' });
    expect(tcPr(0, 1)).toMatchObject({ 'w:gridSpan': '2' });
    expect(tcPr(1, 0)).toMatchObject({ 'w:vMerge': 'restart' });
    expect(tcPr(2, 0)).toMatchObject({ 'w:vMerge': '' });
    expect(attrs(firstChild(firstChild(childElements(rows[0], 'w:tc')[0], 'w:tcPr'), 'w:shd'))['w:fill']).toBe('DDEEFF');
    expect(attrs(allDescendants(rows[0], 'w:top')[0])).toMatchObject({ 'w:val': 'single' });
    expect(paragraphText(childElements(rows[0], 'w:tc')[0])).toBe('A1');
    expect(paragraphText(childElements(rows[1], 'w:tc')[1])).toBe('B2');
  });

  it('writes the page break, floating picture, header and footer field', () => {
    const { view } = exportDocx(authorRichDocument());
    const document = view.xml('word/document.xml');
    const broken = bodyParagraphs(document).filter((paragraph) => firstChild(firstChild(paragraph, 'w:pPr'), 'w:pageBreakBefore'));
    expect(broken.map(paragraphText)).toEqual(['After table']);
    const [anchor] = allDescendants(document, 'wp:anchor');
    expect(attrs(firstChild(anchor, 'wp:extent'))).toEqual({ cx: '914400', cy: '457200' });
    const embed = attrs(allDescendants(anchor, 'a:blip')[0])['r:embed'];
    expect(view.relationships('word/document.xml').get(embed)).toBe('word/media/image1.png');
    const sectPr = allDescendants(document, 'w:sectPr')[0];
    const headerId = attrs(firstChild(sectPr, 'w:headerReference'))['r:id'];
    const footerId = attrs(firstChild(sectPr, 'w:footerReference'))['r:id'];
    const rels = view.relationships('word/document.xml');
    expect(rels.get(headerId)).toBe('word/header1.xml');
    expect(allDescendants(view.xml('word/header1.xml'), 'w:p').map(paragraphText)).toEqual(['Header 머리말']);
    const footer = view.xml(rels.get(footerId)!);
    expect(allDescendants(footer, 'w:fldSimple').map((field) => attrs(field)['w:instr'])).toEqual([' PAGE ']);
    expect(allDescendants(footer, 'w:p').map(paragraphText)).toEqual(['Page 1']);
  });
});

describe('convertHwpxToDocx sections, notes and unsupported objects', () => {
  function authorSections(): HwpDocument {
    const doc = HwpDocument.createEmpty();
    doc.createBlankDocument();
    doc.insertText(0, 0, 0, 'Section one text');
    doc.splitParagraph(0, 0, 16);
    doc.insertText(0, 1, 0, 'Section two');
    doc.createHeaderFooter(0, true, 0);
    doc.insertTextInHeaderFooter(0, true, 0, 0, 0, 'Shared header');
    doc.splitSection(0, 1, 0);
    doc.setPageDef(1, format({ landscape: true }));
    doc.insertFootnote(0, 0, 7);
    const footnote = json<Array<{ ctrlId: string; controlIndex: number }>>(doc.getControls()).find((control) => control.ctrlId === 'fn')!;
    doc.insertTextInFootnote(0, 0, footnote.controlIndex, 0, 0, 'Footnote body');
    doc.insertEquation(0, 0, 3, 'a over b', 1000, 0);
    return doc;
  }

  it('writes one sectPr per section with orientation and real footnotes', () => {
    const { view, warnings, bytes } = exportDocx(authorSections());
    expect(validateDocx(bytes)).toEqual([]);
    expect(warnings).toEqual(['docx:equations-dropped']);
    const document = view.xml('word/document.xml');
    const sections = allDescendants(document, 'w:sectPr');
    expect(sections).toHaveLength(2);
    const [portrait, landscape] = sections.map((sectPr) => attrs(firstChild(sectPr, 'w:pgSz')));
    expect(portrait['w:orient']).toBeUndefined();
    expect(landscape['w:orient']).toBe('landscape');
    expect(Number(landscape['w:w'])).toBeGreaterThan(Number(landscape['w:h']));
    // HWP carries the header into the next section; Word does the same when the section has no reference.
    expect(sections.map((sectPr) => childElements(sectPr, 'w:headerReference').length)).toEqual([1, 0]);
    expect(bodyParagraphs(document).map(paragraphText)).toEqual(['Section one text', 'Section two']);
    const reference = allDescendants(document, 'w:footnoteReference');
    expect(reference.map((element) => attrs(element)['w:id'])).toEqual(['1']);
    const notes = childElements(view.xml('word/footnotes.xml'), 'w:footnote');
    expect(notes.map((note) => attrs(note)['w:id'])).toEqual(['-1', '0', '1']);
    expect(paragraphText(childElements(notes[2], 'w:p')[0]).trim()).toBe('Footnote body');
    expect(allDescendants(view.xml('word/settings.xml'), 'w:footnotePr')).toHaveLength(1);
  });
});
