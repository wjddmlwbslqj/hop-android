import { describe, expect, it } from 'vitest';
import { buildForeignPptx, textShape, xfrmAt } from '../test-support/pptx-fixtures';
import { readPptxWithReport } from './pptx-read';

const EMF = new Uint8Array([1, 0, 0, 0, ...new Array(35).fill(0), 0x20, 0x45, 0x4d, 0x46, 0, 0, 0, 0]);
const PNG_1X1 = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0));
const XFRM = xfrmAt(10, 10, 100, 50);

async function read(deck: Parameters<typeof buildForeignPptx>[0]) {
  return readPptxWithReport(await buildForeignPptx(deck), 'f.pptx');
}

const pic = (id: number, rId: string, extra = ''): string =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Pic ${id}" descr="alt ${id}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rId}"/></p:blipFill><p:spPr>${XFRM}${extra}</p:spPr></p:pic>`;
const mediaRel = (rId: string, target: string): string =>
  `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${target}"/>`;

describe('what the import could not keep is counted, never silently dropped (pptx-03)', () => {
  it('counts shapes without a HOP preset as approximated and keeps them as rectangles', async () => {
    const hexagon = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Hex"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${XFRM}<a:prstGeom prst="hexagon"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="00AA00"/></a:solidFill></p:spPr></p:sp>`;
    const { deck, report } = await read({ slideShapes: hexagon });
    expect(report.approximatedShapes).toBe(1);
    expect(deck.slides[0].elements[0]).toMatchObject({ kind: 'shape', preset: 'rect', fill: '#00AA00' });
  });

  it('counts frames the model has no place for (SmartArt) and objects of unknown kinds', async () => {
    const smartArt = '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Diagram"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:graphic></p:graphicFrame>';
    const { deck, report } = await read({ slideShapes: `${smartArt}<p:contentPart r:id="rId9"/>` });
    expect(report.skippedObjects).toBe(2);
    expect(deck.slides[0].elements).toHaveLength(0);
  });

  it('counts a picture whose media part is missing', async () => {
    const { report } = await read({ slideShapes: pic(2, 'rId7'), slideRels: mediaRel('rId7', '../media/gone.png') });
    expect(report.skippedObjects).toBe(1);
  });

  it('keeps EMF pictures as they are and counts them as not drawable here', async () => {
    const { deck, report } = await read({ slideShapes: pic(2, 'rId7'), slideRels: mediaRel('rId7', '../media/logo.emf'), parts: { 'ppt/media/logo.emf': EMF } });
    expect(report.unrenderableImages).toBe(1);
    const image = deck.slides[0].elements[0];
    expect(image.kind === 'image' && image.mime).toBe('image/x-emf');
    expect(image.kind === 'image' && image.alt).toBe('alt 2');
  });

  it('decides the picture type by its bytes, not by a misleading extension', async () => {
    const { deck } = await read({ slideShapes: pic(2, 'rId7'), slideRels: mediaRel('rId7', '../media/photo.jpg'), parts: { 'ppt/media/photo.jpg': PNG_1X1 } });
    const image = deck.slides[0].elements[0];
    expect(image.kind === 'image' && image.mime).toBe('image/png');
    expect(image.kind === 'image' && image.dataUrl.startsWith('data:image/png;base64,')).toBe(true);
  });

  it('counts tables whose merged cells became single cells', async () => {
    const cell = (extra: string) => `<a:tc ${extra}><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>x</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`;
    const table = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="500000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/><a:tblGrid><a:gridCol w="1000000"/><a:gridCol w="1000000"/></a:tblGrid><a:tr h="500000">${cell('gridSpan="2"')}${cell('hMerge="1"')}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
    const { deck, report } = await read({ slideShapes: table });
    expect(report.mergedTables).toBe(1);
    const element = deck.slides[0].elements[0];
    expect(element.kind === 'table' && element.rows[0].cells).toHaveLength(2);
    expect(element.kind === 'table' && element.headerRow).toBe(true);
  });

  it('reports nothing for an ordinary slide', async () => {
    const { report } = await read({ slideShapes: textShape(2, 'Plain', { xfrm: XFRM }) });
    expect(Object.values(report).every((count) => count === 0)).toBe(true);
  });
});

describe('placeholders, text and notes of files from other applications', () => {
  it('takes the position and the size of a placeholder from the layout and the master', async () => {
    const master = textShape(2, 'Master title', { ph: 'type="title"', xfrm: xfrmAt(36, 22, 648, 90) });
    const style = '<p:txStyles><p:titleStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="4400" b="1"/></a:lvl1pPr></p:titleStyle></p:txStyles>';
    const { deck } = await read({ masterShapes: master, masterTxStyles: style, slideShapes: textShape(2, 'My title', { ph: 'type="title"' }) });
    const title = deck.slides[0].elements[0];
    expect(title).toMatchObject({ kind: 'text', x: 36, y: 22, w: 648, h: 90 });
    expect(title.kind === 'text' && title.paragraphs[0]).toMatchObject({ align: 'center', runs: [{ text: 'My title', fontSize: 44, bold: true }] });
  });

  it('lets the layout override the master position', async () => {
    const master = textShape(2, '', { ph: 'type="body" idx="1"', xfrm: xfrmAt(0, 0, 100, 100) });
    const layout = textShape(2, '', { ph: 'type="body" idx="1"', xfrm: xfrmAt(50, 60, 300, 200) });
    const { deck } = await read({ masterShapes: master, layoutShapes: layout, slideShapes: textShape(2, 'Body', { ph: 'type="body" idx="1"' }) });
    expect(deck.slides[0].elements[0]).toMatchObject({ x: 50, y: 60, w: 300, h: 200 });
  });

  it('drops an empty placeholder (it shows nothing) but keeps an empty text box of the file', async () => {
    const empty = textShape(2, '', { ph: 'type="body" idx="1"', xfrm: XFRM });
    const box = textShape(3, '', { xfrm: XFRM, props: '<a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill>' });
    const { deck } = await read({ slideShapes: empty + box });
    expect(deck.slides[0].elements).toHaveLength(1);
    expect(deck.slides[0].elements[0]).toMatchObject({ fill: '#FFFF00' });
  });

  it('reads fractional sizes and exact line spacing', async () => {
    const body = '<p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>' + XFRM + '</p:spPr><p:txBody><a:bodyPr anchor="b"/><a:lstStyle/>' +
      '<a:p><a:pPr><a:lnSpc><a:spcPts val="2400"/></a:lnSpc></a:pPr><a:r><a:rPr sz="1450" b="true"/><a:t>a</a:t></a:r></a:p></p:txBody></p:sp>';
    const el = (await read({ slideShapes: body })).deck.slides[0].elements[0];
    expect(el.kind === 'text' && el.verticalAlign).toBe('bottom');
    expect(el.kind === 'text' && el.paragraphs[0].runs[0]).toMatchObject({ fontSize: 14.5, bold: true });
    expect(el.kind === 'text' && el.paragraphs[0].lineHeight).toBeCloseTo(24 / 14.5, 1);
  });

  it('reads the notes body only, not the slide number or other placeholders of the notes page', async () => {
    const notes = '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree>' +
      '<p:sp><p:nvSpPr><p:cNvPr id="2" name="n"/><p:cNvSpPr/><p:nvPr><p:ph type="sldNum" idx="5"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:fld type="slidenum"><a:t>7</a:t></a:fld></a:p></p:txBody></p:sp>' +
      '<p:sp><p:nvSpPr><p:cNvPr id="3" name="b"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>First</a:t></a:r></a:p><a:p><a:r><a:t>Second</a:t></a:r></a:p></p:txBody></p:sp>' +
      '</p:spTree></p:cSld></p:notes>';
    const { deck } = await read({
      slideRels: '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>',
      parts: { 'ppt/notesSlides/notesSlide1.xml': notes },
    });
    expect(deck.slides[0].notes).toBe('First\nSecond');
  });

  it('reads a transition PowerPoint wrapped in mc:AlternateContent', async () => {
    const tail = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="p14"><p:transition spd="slow"><p:push dir="u"/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow"><p:push dir="u"/></p:transition></mc:Fallback></mc:AlternateContent>';
    expect((await read({ slideTail: tail })).deck.slides[0].transition).toBe('push');
  });

  it('opens slides in numeric order when the file has no slide list', async () => {
    const bytes = await buildForeignPptx({
      parts: {
        'ppt/presentation.xml': '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldSz cx="12192000" cy="6858000"/></p:presentation>',
        'ppt/slides/slide10.xml': '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="x"><p:cSld name="ten"><p:spTree/></p:cSld></p:sld>',
        'ppt/slides/slide2.xml': '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="x"><p:cSld name="two"><p:spTree/></p:cSld></p:sld>',
      },
    });
    const { deck } = await readPptxWithReport(bytes, 'f.pptx');
    expect(deck.slides.map((s) => s.title)).toEqual(['Foreign slide', 'two', 'ten']);
  });
});
