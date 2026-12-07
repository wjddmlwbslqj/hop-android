import { beforeAll, describe, expect, it } from 'vitest';
import { convertDocxToHwpx, convertHwpxToDocx } from './index';
import { anchoredImage, buildDocx, inlineImage, paragraph, run, TINY_PNG, type DocxFixture } from './test-support/docx-fixture';
import { fingerprint, type DocumentFingerprint } from './test-support/engine-fingerprint';
import { validateDocx } from './test-support/docx-validator';
import { initRhwpEngine, loadEngineDocument, type HwpDocument } from './test-support/wasm-engine';
import { readZip } from './zip';

beforeAll(initRhwpEngine);

const NUMBERING = '<w:abstractNum w:abstractNumId="0">'
  + '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>'
  + '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="ganada"/><w:lvlText w:val="%2)"/></w:lvl></w:abstractNum>'
  + '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl></w:abstractNum>'
  + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>';

const listItem = (text: string, numId: number, level = 0): string =>
  paragraph(run(text), `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${numId}"/></w:numPr>`);

const tcBorders = '<w:tcBorders><w:top w:val="single" w:sz="8" w:color="404040"/><w:left w:val="dashed" w:sz="4"/>'
  + '<w:bottom w:val="double" w:sz="6" w:color="FF0000"/><w:right w:val="nil"/></w:tcBorders>';
const cell = (text: string, width: number, tcPr = ''): string =>
  `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${tcPr}</w:tcPr>${paragraph(run(text))}</w:tc>`;
const TABLE = '<w:tbl><w:tblPr><w:jc w:val="center"/><w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="100" w:type="dxa"/>'
  + '<w:bottom w:w="40" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/><w:gridCol w:w="2500"/></w:tblGrid>'
  + `<w:tr><w:trPr><w:tblHeader/></w:trPr>${cell('머리 1', 5000, `<w:gridSpan w:val="2"/>${tcBorders}<w:shd w:val="clear" w:fill="DDEEFF"/>`)}`
  + `${cell('머리 2', 2500, '<w:vAlign w:val="center"/>')}</w:tr>`
  + `<w:tr><w:trPr><w:trHeight w:val="600" w:hRule="atLeast"/></w:trPr>${cell('세로 병합', 2000, '<w:vMerge w:val="restart"/><w:vAlign w:val="bottom"/>')}`
  + `${cell('B2', 3000)}${cell('C2', 2500, '<w:tcMar><w:left w:w="300" w:type="dxa"/></w:tcMar>')}</w:tr>`
  + `<w:tr>${cell('', 2000, '<w:vMerge/>')}${cell('B3', 3000)}${cell('C3', 2500)}</w:tr></w:tbl>`;

const SECTION_ONE = '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:footerReference w:type="default" r:id="rIdFooter"/>'
  + '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1080" w:bottom="1440" w:left="1800" w:header="720" w:footer="600" w:gutter="0"/></w:sectPr>';
const SECTION_TWO = '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
  + '<w:pgMar w:top="1080" w:right="1080" w:bottom="1080" w:left="1080" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr>';

/** Exercises every fidelity target that DOCX -> HWPX -> DOCX must keep. */
const RICH_FIXTURE: DocxFixture = {
  numbering: NUMBERING,
  headers: { rIdHeader: paragraph(run('머리말 Header'), '<w:jc w:val="right"/>') },
  footers: { rIdFooter: paragraph(run('꼬리말 Footer'), '<w:jc w:val="center"/>') },
  media: { rIdImage: { name: 'image1.png', bytes: TINY_PNG } },
  body: paragraph(run('변환 왕복 시험', '<w:b/><w:sz w:val="32"/>'), '<w:jc w:val="center"/><w:spacing w:after="240"/>')
    + paragraph(run('Plain ') + run('bold', '<w:b/>') + run(' ') + run('italic', '<w:i/>') + run(' ')
      + run('double', '<w:u w:val="double"/>') + run(' ') + run('strike', '<w:strike/>') + run(' ')
      + run('red', '<w:color w:val="C00000"/>') + run(' ') + run('mark', '<w:highlight w:val="yellow"/>') + run(' ')
      + run('shade', '<w:shd w:val="clear" w:fill="CCE8CF"/>') + run(' E=mc') + run('2', '<w:vertAlign w:val="superscript"/>')
      + run(' H') + run('2', '<w:vertAlign w:val="subscript"/>') + run('O'))
    + paragraph(run('Arial 14pt 바탕 글꼴', '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="바탕"/><w:sz w:val="28"/>'))
    + paragraph(run('양쪽 정렬과 첫 줄 들여쓰기, 1.5 줄 간격을 쓰는 긴 문단입니다. '.repeat(4)),
      '<w:spacing w:before="120" w:after="200" w:line="360" w:lineRule="auto"/><w:ind w:firstLine="400"/><w:jc w:val="both"/>')
    + paragraph(run('Hanging indent with exact spacing and a right indent. '.repeat(3)),
      '<w:spacing w:line="300" w:lineRule="exact"/><w:ind w:left="720" w:right="360" w:hanging="360"/>')
    + paragraph(`${run('Left')}<w:r><w:tab/></w:r>${run('Center')}<w:r><w:tab/></w:r>${run('Right')}<w:r><w:br/></w:r>${run('Next line')}`,
      '<w:tabs><w:tab w:val="center" w:pos="4500"/><w:tab w:val="right" w:leader="dot" w:pos="9000"/></w:tabs>')
    + listItem('첫 번째 항목', 1) + listItem('하위 항목', 1, 1) + listItem('두 번째 항목', 1)
    + listItem('글머리 하나', 2) + listItem('글머리 둘', 2)
    + paragraph(run('Before the page break'))
    + paragraph(`<w:r><w:br w:type="page"/></w:r>${run('After the page break')}`)
    + TABLE
    + paragraph(run('Inline ') + inlineImage('rIdImage', 1828800, 914400) + run(' picture'))
    + paragraph(run('Floating picture') + anchoredImage('rIdImage', 914400, 914400, 4572000, 1828800), `<w:jc w:val="left"/>${SECTION_ONE}`)
    + paragraph(run('가로 방향 구역'), '<w:keepNext/>')
    + paragraph(run('Landscape body text.'))
    + SECTION_TWO,
};

function load(bytes: Uint8Array): HwpDocument {
  return loadEngineDocument(convertDocxToHwpx(bytes).bytes);
}

/** DOCX -> engine -> DOCX -> engine; returns both engine views and the exported DOCX. */
function roundTrip(docx: Uint8Array): { first: DocumentFingerprint; second: DocumentFingerprint; exported: Uint8Array; warnings: string[] } {
  const firstDoc = load(docx);
  const exported = convertHwpxToDocx(firstDoc.exportHwpx());
  const secondDoc = load(exported.bytes);
  return { first: fingerprint(firstDoc), second: fingerprint(secondDoc), exported: exported.bytes, warnings: exported.warnings };
}

const documentXml = (docx: Uint8Array): string => new TextDecoder().decode(readZip(docx).get('word/document.xml'));

describe('DOCX -> HWPX -> DOCX round trip', () => {
  it('keeps text, formatting, lists, tables, pictures and pagination', () => {
    const { first, second, exported, warnings } = roundTrip(buildDocx(RICH_FIXTURE));
    expect(warnings).toEqual([]);
    expect(validateDocx(exported)).toEqual([]);
    // The first load is rich, so equality below is meaningful.
    expect(first.pageDefs).toHaveLength(2);
    expect(first.pages).toBeGreaterThanOrEqual(3);
    expect(first.tables).toHaveLength(1);
    expect(first.tables[0]).toMatchObject({ rows: 3, cols: 3 });
    expect(first.pictures.map((picture) => picture.treatAsChar).sort()).toEqual([false, true]);
    expect(first.paragraphs[0].map((para) => para.para.headType)).toEqual(expect.arrayContaining(['Number', 'Bullet']));
    expect(first.paragraphs[0].some((para) => para.runs.some((entry) => entry.char.superscript === true))).toBe(true);
    expect(second).toEqual(first);
  });

  it('reaches a fixed point after one export', () => {
    const { exported } = roundTrip(buildDocx(RICH_FIXTURE));
    const again = convertHwpxToDocx(load(exported).exportHwpx());
    expect(documentXml(again.bytes)).toBe(documentXml(exported));
  });
});
