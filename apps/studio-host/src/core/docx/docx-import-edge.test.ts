import { unzipSync, zipSync } from 'fflate';
import { beforeAll, describe, expect, it } from 'vitest';
import { convertDocxToHwpx } from './index';
import { buildDocx, paragraph, run, type DocxFixture } from './test-support/docx-fixture';
import { initRhwpEngine, json, loadEngineDocument, sectionTexts, type HwpDocument } from './test-support/wasm-engine';

beforeAll(initRhwpEngine);

function convert(fixture: DocxFixture): { doc: HwpDocument; warnings: string[] } {
  const result = convertDocxToHwpx(buildDocx(fixture));
  return { doc: loadEngineDocument(result.bytes), warnings: result.warnings };
}

describe('convertDocxToHwpx edge cases', () => {
  it('loads an empty body as one empty paragraph', () => {
    const { doc } = convert({ body: '' });
    expect(doc.getSectionCount()).toBe(1);
    expect(sectionTexts(doc, 0)).toEqual(['']);
    expect(doc.pageCount()).toBe(1);
  });

  it('repairs short table grids and fills ragged rows', () => {
    const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${paragraph(run(text))}</w:tc>`;
    const grid = '<w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>';
    const { doc, warnings } = convert({ body: `<w:tbl><w:tblPr/>${grid}<w:tr>${cell('a')}${cell('b')}</w:tr><w:tr>${cell('c')}</w:tr></w:tbl>` });
    expect(warnings).toContain('docx:table-grid-repaired');
    const controls = json<{ ctrlId: string; para: number; controlIndex: number }[]>(doc.getControls());
    const table = controls.find((control) => control.ctrlId === 'tbl')!;
    expect(json(doc.getTableDimensions(0, table.para, table.controlIndex))).toMatchObject({ rowCount: 2, colCount: 2 });
    expect(doc.getTextInCell(0, table.para, table.controlIndex, 2, 0, 0, 5)).toBe('c');
  });

  it('skips tracked deletions and hidden text but keeps insertions', () => {
    const { doc, warnings } = convert({
      body: paragraph(`${run('Keep ')}<w:del w:id="1" w:author="a"><w:r><w:delText>gone</w:delText></w:r></w:del>`
        + `<w:ins w:id="2" w:author="a">${run('added')}</w:ins>${run(' hidden', '<w:vanish/>')}`),
    });
    expect(warnings).toContain('docx:tracked-deletions-dropped');
    expect(sectionTexts(doc, 0)).toEqual(['Keep added']);
  });

  it('prefers the DrawingML/choice branch of mc:AlternateContent and drops shapes with a warning', () => {
    const shape = '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline><wp:extent cx="127000" cy="127000"/><wp:docPr id="3" name="Shape"/>'
      + '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"/></a:graphic></wp:inline></w:drawing></mc:Choice>'
      + `<mc:Fallback>${run('fallback text')}</mc:Fallback></mc:AlternateContent></w:r>`;
    const { doc, warnings } = convert({ body: paragraph(run('Before') + shape + run(' after')) });
    expect(warnings).toContain('docx:shapes-dropped');
    expect(sectionTexts(doc, 0)).toEqual(['Before after']);
  });

  it('survives the engine HWPX and HWP save paths', () => {
    const { doc } = convert({
      body: paragraph(run('저장 테스트', '<w:b/>')) + paragraph(run('Second'), '<w:pageBreakBefore/>'),
    });
    for (const saved of [doc.exportHwpx(), doc.exportHwp()]) {
      const reloaded = loadEngineDocument(saved);
      expect(sectionTexts(reloaded, 0)).toEqual(['저장 테스트', 'Second']);
      expect(reloaded.pageCount()).toBe(2);
      expect(json(reloaded.getCharPropertiesAt(0, 0, 0))).toMatchObject({ bold: true });
    }
  });

  it('rejects packages without a main document part', () => {
    expect(() => convertDocxToHwpx(buildDocxWithoutDocument())).toThrow('DOCX_INVALID');
  });
});

function buildDocxWithoutDocument(): Uint8Array {
  const entries = unzipSync(buildDocx({ body: paragraph(run('x')) }));
  delete entries['word/document.xml'];
  return zipSync(entries);
}
