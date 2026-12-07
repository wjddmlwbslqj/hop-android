import { beforeAll, describe, expect, it } from 'vitest';
import { convertDocxToHwpx } from './index';
import { buildDocx, paragraph, run, type DocxFixture } from './test-support/docx-fixture';
import { initRhwpEngine, json, loadEngineDocument, sectionTexts, type HwpDocument } from './test-support/wasm-engine';

beforeAll(initRhwpEngine);

interface CharProps { fontFamilies: string[]; fontSize: number; bold: boolean; italic: boolean; underline: boolean;
  strikethrough: boolean; textColor: string; shadeColor: string; superscript: boolean; subscript: boolean }
interface ParaProps { alignment: string; marginLeft: number; marginRight: number; indent: number; spacingBefore: number;
  spacingAfter: number; lineSpacing: number; lineSpacingType: string; headType: string }
interface PageDef { width: number; height: number; marginLeft: number; marginRight: number; marginTop: number;
  marginBottom: number; marginHeader: number; marginFooter: number; landscape: boolean }

function convert(fixture: DocxFixture): { doc: HwpDocument; warnings: string[] } {
  const result = convertDocxToHwpx(buildDocx(fixture));
  return { doc: loadEngineDocument(result.bytes), warnings: result.warnings };
}

const charAt = (doc: HwpDocument, para: number, offset = 0) => json<CharProps>(doc.getCharPropertiesAt(0, para, offset));
const paraAt = (doc: HwpDocument, para: number) => json<ParaProps>(doc.getParaPropertiesAt(0, para));
const pageDef = (doc: HwpDocument, section: number) => json<PageDef>(doc.getPageDef(section));

/** getParaPropertiesAt reports margins/indent as HWPUNIT / 75 px and spacing as 2 x HWPUNIT / 75 px (1 decimal). */
const oneDecimal = (value: number) => Math.round(value * 10) / 10;
const twipsToMarginPx = (twips: number) => oneDecimal((twips * 5) / 75);
const twipsToSpacingPx = (twips: number) => oneDecimal((twips * 10) / 75);

const SECT_A4 = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1080" w:bottom="1440" w:left="1800" w:header="720" w:footer="600" w:gutter="0"/>';

describe('convertDocxToHwpx text', () => {
  it('keeps paragraph texts, Korean text and whitespace', () => {
    const { doc, warnings } = convert({
      body: paragraph(run('Hello ') + run('world'))
        + paragraph(run('한글 문서 변환 테스트입니다.'))
        + paragraph('')
        + paragraph(`${run('A')}<w:r><w:tab/></w:r>${run('B')}`),
    });
    expect(warnings).toEqual([]);
    expect(doc.getSectionCount()).toBe(1);
    const texts = sectionTexts(doc, 0);
    expect(texts.slice(0, 3)).toEqual(['Hello world', '한글 문서 변환 테스트입니다.', '']);
    expect(texts[3]).toMatch(/^A\tB$/);
  });

  it('maps run formatting to character properties', () => {
    const { doc } = convert({
      body: paragraph(
        run('Bold', '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="바탕"/><w:b/><w:sz w:val="28"/>')
        + run('Ital', '<w:i/><w:color w:val="FF0000"/><w:u w:val="single"/>')
        + run('Mark', '<w:strike/><w:highlight w:val="yellow"/>')
        + run('Up', '<w:vertAlign w:val="superscript"/>'),
      ),
    });
    const bold = charAt(doc, 0, 0);
    expect(bold).toMatchObject({ bold: true, italic: false, fontSize: 1400 });
    expect(bold.fontFamilies[0]).toBe('바탕');
    expect(bold.fontFamilies[1]).toBe('Arial');
    expect(charAt(doc, 0, 4)).toMatchObject({ bold: false, italic: true, underline: true, textColor: '#ff0000', fontSize: 1000 });
    expect(charAt(doc, 0, 8)).toMatchObject({ strikethrough: true, shadeColor: '#ffff00' });
    expect(charAt(doc, 0, 12)).toMatchObject({ superscript: true });
  });

  it('flattens docDefaults and style inheritance', () => {
    const { doc } = convert({
      styles: '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="맑은 고딕"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>'
        + '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
        + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        + '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>'
        + '<w:pPr><w:keepNext/><w:spacing w:before="240" w:after="0"/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:color w:val="2F5496"/><w:sz w:val="32"/></w:rPr></w:style>'
        + '<w:style w:type="character" w:styleId="Emph"><w:name w:val="Emph"/><w:rPr><w:i/></w:rPr></w:style>',
      body: paragraph(run('Title'), '<w:pStyle w:val="Heading1"/>')
        + paragraph(run('Body ') + run('emph', '<w:rStyle w:val="Emph"/>')),
    });
    expect(charAt(doc, 0)).toMatchObject({ bold: true, fontSize: 1600, textColor: '#2f5496' });
    expect(charAt(doc, 0).fontFamilies[1]).toBe('Calibri');
    expect(paraAt(doc, 0)).toMatchObject({ alignment: 'center', spacingBefore: twipsToSpacingPx(240), spacingAfter: 0 });
    expect(charAt(doc, 1)).toMatchObject({ bold: false, italic: false, fontSize: 1100 });
    expect(charAt(doc, 1, 5)).toMatchObject({ italic: true, fontSize: 1100 });
    expect(paraAt(doc, 1)).toMatchObject({ spacingAfter: twipsToSpacingPx(160), lineSpacingType: 'Percent', lineSpacing: 108 });
  });

  it('maps paragraph alignment, indents, spacing and line spacing', () => {
    const { doc } = convert({
      body: paragraph(run('Indented'), '<w:jc w:val="both"/><w:ind w:left="1440" w:right="720" w:firstLine="360"/><w:spacing w:before="120" w:after="240" w:line="360" w:lineRule="auto"/>')
        + paragraph(run('Hanging'), '<w:jc w:val="right"/><w:ind w:left="720" w:hanging="360"/><w:spacing w:line="400" w:lineRule="exact"/>'),
    });
    expect(paraAt(doc, 0)).toMatchObject({
      alignment: 'justify',
      marginLeft: twipsToMarginPx(1440),
      marginRight: twipsToMarginPx(720),
      indent: twipsToMarginPx(360),
      spacingBefore: twipsToSpacingPx(120),
      spacingAfter: twipsToSpacingPx(240),
      lineSpacingType: 'Percent',
      lineSpacing: 150,
    });
    // Word hangs line 1 out of the left indent; HWP indents lines 2+ by the left margin.
    expect(paraAt(doc, 1)).toMatchObject({ alignment: 'right', marginLeft: twipsToMarginPx(360), indent: -twipsToMarginPx(360), lineSpacingType: 'Fixed' });
  });

  it('turns page breaks into pages', () => {
    const { doc } = convert({
      body: paragraph(run('Page one'))
        + paragraph(`${run('Still one')}<w:r><w:br w:type="page"/></w:r>${run('Page two')}`)
        + paragraph(run('Page three'), '<w:pageBreakBefore/>'),
    });
    expect(sectionTexts(doc, 0)).toEqual(['Page one', 'Still one', 'Page two', 'Page three']);
    expect(doc.pageCount()).toBe(3);
  });
});

describe('convertDocxToHwpx sections', () => {
  it('applies page size, margins and header/footer distances from sectPr', () => {
    const { doc } = convert({ body: paragraph(run('Body')) + `<w:sectPr>${SECT_A4}</w:sectPr>` });
    const page = pageDef(doc, 0);
    expect(page).toMatchObject({ marginLeft: 9000, marginRight: 5400, landscape: false });
    expect(Math.abs(page.width - 59530)).toBeLessThanOrEqual(5);
    expect(Math.abs(page.height - 84190)).toBeLessThanOrEqual(5);
    // HWP measures header/footer areas inside the top/bottom margins.
    expect(page.marginTop + page.marginHeader).toBe(7200);
    expect(page.marginTop).toBe(3600);
    expect(page.marginBottom + page.marginFooter).toBe(7200);
    expect(page.marginFooter).toBe(3000);
  });

  it('creates one HWPX section per DOCX section with its own page setup', () => {
    const landscape = '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360" w:gutter="0"/>';
    const { doc } = convert({
      body: paragraph(run('Portrait'), `<w:sectPr>${SECT_A4}</w:sectPr>`)
        + paragraph(run('가로 구역'))
        + `<w:sectPr>${landscape}</w:sectPr>`,
    });
    expect(doc.getSectionCount()).toBe(2);
    expect(sectionTexts(doc, 0)).toEqual(['Portrait']);
    expect(sectionTexts(doc, 1)).toEqual(['가로 구역']);
    expect(pageDef(doc, 0).landscape).toBe(false);
    const second = pageDef(doc, 1);
    expect(second.landscape).toBe(true);
    expect(second.marginLeft).toBe(3600);
    expect(doc.pageCount()).toBe(2);
  });

  it('keeps default header and footer text', () => {
    const { doc } = convert({
      headers: { rIdHeader: paragraph(run('머리말 Header')) },
      footers: { rIdFooter: paragraph(run('Footer text')) },
      body: paragraph(run('Body'))
        + `<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:footerReference w:type="default" r:id="rIdFooter"/>${SECT_A4}</w:sectPr>`,
    });
    expect(json<{ exists: boolean; text: string }>(doc.getHeaderFooter(0, true, 0))).toMatchObject({ exists: true, text: '머리말 Header' });
    expect(json<{ exists: boolean; text: string }>(doc.getHeaderFooter(0, false, 0))).toMatchObject({ exists: true, text: 'Footer text' });
    expect(sectionTexts(doc, 0)).toEqual(['Body']);
  });
});
