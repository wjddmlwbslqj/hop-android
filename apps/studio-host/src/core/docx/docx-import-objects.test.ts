import { beforeAll, describe, expect, it } from 'vitest';
import { convertDocxToHwpx } from './index';
import {
  anchoredImage, buildDocx, inlineImage, paragraph, run, TINY_PNG, type DocxFixture,
} from './test-support/docx-fixture';
import { initRhwpEngine, json, loadEngineDocument, sectionTexts, type HwpDocument } from './test-support/wasm-engine';

beforeAll(initRhwpEngine);

interface Control { ctrlId: string; para: number; controlIndex: number }
interface CellInfo { row: number; col: number; rowSpan: number; colSpan: number }
interface Picture { width: number; height: number; treatAsChar: boolean; horzRelTo: string; vertRelTo: string;
  horzOffset: number; vertOffset: number }

function convert(fixture: DocxFixture): { doc: HwpDocument; warnings: string[] } {
  const result = convertDocxToHwpx(buildDocx(fixture));
  return { doc: loadEngineDocument(result.bytes), warnings: result.warnings };
}

const bodyControls = (doc: HwpDocument, id: string) =>
  json<Control[]>(doc.getControls()).filter((control) => control.ctrlId === id);

const BORDERS = '<w:tblBorders><w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/>'
  + '<w:right w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders>';
const cell = (content: string, tcPr = '') => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${tcPr}</w:tcPr>${content}</w:tc>`;
const textCell = (text: string, tcPr = '') => cell(paragraph(run(text)), tcPr);
const table = (rows: string, columns = 3) =>
  `<w:tbl><w:tblPr>${BORDERS}</w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(columns)}</w:tblGrid>${rows}</w:tbl>`;

describe('convertDocxToHwpx tables', () => {
  it('maps grid, gridSpan and vMerge to HWP cells', () => {
    const { doc } = convert({
      body: paragraph(run('Before'))
        + table(`<w:tr>${textCell('A1', '<w:gridSpan w:val="2"/>')}${textCell('C1', '<w:vMerge w:val="restart"/><w:shd w:val="clear" w:fill="FFFF00"/>')}</w:tr>`
          + `<w:tr>${textCell('A2')}${textCell('나2', '<w:vAlign w:val="center"/>')}${cell(paragraph(''), '<w:vMerge/>')}</w:tr>`)
        + paragraph(run('After')),
    });
    expect(sectionTexts(doc, 0)).toEqual(['Before', '', 'After']);
    const [tableControl] = bodyControls(doc, 'tbl');
    expect(tableControl?.para).toBe(1);
    expect(json(doc.getTableDimensions(0, 1, 0))).toEqual({ rowCount: 2, colCount: 3, cellCount: 4 });
    const cells = [0, 1, 2, 3].map((index) => ({
      info: json<CellInfo>(doc.getCellInfo(0, 1, 0, index)),
      text: doc.getTextInCell(0, 1, 0, index, 0, 0, 10),
    }));
    expect(cells).toEqual([
      { info: { row: 0, col: 0, rowSpan: 1, colSpan: 2 }, text: 'A1' },
      { info: { row: 0, col: 2, rowSpan: 2, colSpan: 1 }, text: 'C1' },
      { info: { row: 1, col: 0, rowSpan: 1, colSpan: 1 }, text: 'A2' },
      { info: { row: 1, col: 1, rowSpan: 1, colSpan: 1 }, text: '나2' },
    ]);
  });

  it('keeps nested tables inside cells', () => {
    const inner = table(`<w:tr>${textCell('x')}${textCell('y')}</w:tr>`, 2);
    const { doc, warnings } = convert({
      body: table(`<w:tr>${cell(paragraph(run('outer')) + inner + paragraph(''))}${textCell('right')}</w:tr>`, 2),
    });
    expect(warnings).toEqual([]);
    // The first body paragraph also carries the section/column definition controls.
    const [outer] = bodyControls(doc, 'tbl');
    const { para, controlIndex } = outer!;
    expect(json(doc.getTableDimensions(0, para, controlIndex))).toMatchObject({ rowCount: 1, colCount: 2 });
    expect(doc.getTextInCell(0, para, controlIndex, 0, 0, 0, 10)).toBe('outer');
    expect(doc.getTextInCell(0, para, controlIndex, 1, 0, 0, 10)).toBe('right');
    const path = JSON.stringify([{ controlIndex, cellIndex: 0, cellParaIndex: 1 }, { controlIndex: 0, cellIndex: 0, cellParaIndex: 0 }]);
    expect(json(doc.getTableDimensionsByPath(0, para, path))).toMatchObject({ rowCount: 1, colCount: 2, cellCount: 2 });
  });
});

describe('convertDocxToHwpx images', () => {
  const media = { rIdImg: { name: 'image1.png', bytes: TINY_PNG } };

  it('embeds inline pictures with their DOCX extent', () => {
    const { doc, warnings } = convert({ media, body: paragraph(run('Picture: ') + inlineImage('rIdImg', 1905000, 952500)) });
    expect(warnings).toEqual([]);
    const [picture] = bodyControls(doc, 'gso');
    expect(picture).toBeDefined();
    const props = json<Picture>(doc.getPictureProperties(0, picture!.para, picture!.controlIndex));
    expect(props).toMatchObject({ width: 15000, height: 7500, treatAsChar: true });
  });

  it('positions anchored pictures relative to the paper edge', () => {
    const { doc } = convert({ media, body: paragraph(run('Anchored') + anchoredImage('rIdImg', 1270000, 635000, 127000, 254000)) });
    const [picture] = bodyControls(doc, 'gso');
    const props = json<Picture>(doc.getPictureProperties(0, picture!.para, picture!.controlIndex));
    expect(props).toMatchObject({ width: 10000, height: 5000, treatAsChar: false, horzRelTo: 'Paper', vertRelTo: 'Paper', horzOffset: 1000, vertOffset: 2000 });
  });

  it('skips metafiles with a warning', () => {
    const emf = Uint8Array.from([1, 0, 0, 0, 0x6c, 0, 0, 0, 0, 0, 0, 0, 0x20, 0x45, 0x4d, 0x46]);
    const { doc, warnings } = convert({ media: { rIdImg: { name: 'image1.emf', bytes: emf } }, body: paragraph(run('Text') + inlineImage('rIdImg', 127000, 127000)) });
    expect(warnings).toContain('docx:unsupported-image-skipped');
    expect(bodyControls(doc, 'gso')).toHaveLength(0);
    expect(sectionTexts(doc, 0)).toEqual(['Text']);
  });
});

const NUMBERING = '<w:abstractNum w:abstractNumId="0">'
  + '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>'
  + '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2)"/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl>'
  + '</w:abstractNum><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>'
  + '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>'
  + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>';
const listItem = (text: string, numId: number, level = 0) =>
  paragraph(run(text), `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${numId}"/></w:numPr>`);

describe('convertDocxToHwpx lists and flattened content', () => {
  it('maps numbering.xml lists to HWP numbering and bullets', () => {
    const { doc } = convert({
      numbering: NUMBERING,
      body: listItem('First', 1) + listItem('Nested', 1, 1) + listItem('Second', 1) + listItem('Dot', 2),
    });
    const props = [0, 1, 2, 3].map((index) => json<{ headType: string; paraLevel: number; numberingId: number }>(doc.getParaPropertiesAt(0, index)));
    expect(props.map((item) => item.headType)).toEqual(['Number', 'Number', 'Number', 'Bullet']);
    expect(props.map((item) => item.paraLevel)).toEqual([0, 1, 0, 0]);
    expect(props[0]!.numberingId).toBe(props[2]!.numberingId);
    expect(sectionTexts(doc, 0)).toEqual(['First', 'Nested', 'Second', 'Dot']);
    const svg = doc.renderPageSvg(0);
    expect(svg).toContain('>•<');
  });

  it('keeps visible text of hyperlinks, fields and footnotes', () => {
    const field = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
      + `<w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('7')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const { doc, warnings } = convert({
      footnotes: `<w:footnote w:id="1">${paragraph(run('Note body'))}</w:footnote>`,
      body: paragraph(`<w:hyperlink r:id="rIdMissing">${run('Link')}</w:hyperlink>${run(' page ')}${field}`)
        + paragraph(`${run('Claim')}<w:r><w:footnoteReference w:id="1"/></w:r>`),
    });
    expect(warnings).toEqual(expect.arrayContaining(['docx:fields-flattened', 'docx:footnotes-flattened']));
    const texts = sectionTexts(doc, 0);
    expect(texts.slice(0, 2)).toEqual(['Link page 7', 'Claim1']);
    expect(texts.at(-1)).toBe('1) Note body');
  });
});
