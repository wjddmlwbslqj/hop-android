import { HwpDocument } from '@wasm/rhwp.js';
import { beforeAll, describe, expect, it } from 'vitest';
import type { DocumentInfo } from '@/upstream/core';
import { createEmptySheet, createWorkbook } from '../../spreadsheet/engine/workbook-model';
import { buildSheetTableSnapshot, insertSheetTableIntoDocument } from '../../spreadsheet/table-insert';
import {
  createBlankDocument,
  createBridgeLike,
  loadRhwp,
  makePng,
} from '../../test-support/real-rhwp';
import {
  createBlankDocxDocument,
  exportWasmToDocx,
  isDocxBytes,
  isZipBytes,
  loadDocxIntoWasm,
  parseDocxBytes,
  readZipEntries,
  writeZipEntries,
} from './index';
import { attr, childElements, findDescendants, firstChild, parseXml, textContent, type XmlElement } from './xml';

function makeDocxTarget(doc: ReturnType<typeof createBlankDocument>) {
  return {
    fileName: 'untitled.docx',
    doc: doc as unknown as Parameters<typeof loadDocxIntoWasm>[0]['doc'],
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

describe('OOXML DOCX codec', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('round-trips ZIP archives with store and deflate payloads and parses XML safely', async () => {
    const repeated = new TextEncoder().encode('HOP DOCX OOXML Test Payload '.repeat(40));
    const tiny = new TextEncoder().encode('hi');
    const zipped = await writeZipEntries([
      { name: 'small.txt', data: tiny },
      { name: 'large.txt', data: repeated },
    ]);
    expect(isZipBytes(zipped)).toBe(true);
    const entries = await readZipEntries(zipped);
    expect(entries.get('small.txt')).toEqual(tiny);
    expect(entries.get('large.txt')).toEqual(repeated);

    const parsed = parseXml(
      '<?xml version="1.0"?><w:document xmlns:w="http://example.com"><!-- comment --><w:body><w:p><w:r><w:t xml:space="preserve">Hello &amp; 세계 </w:t></w:r></w:p><w:sectPr w:w="11906"/></w:body></w:document>',
    );
    const body = firstChild(parsed, 'body')!;
    const sectPr = firstChild(body, 'sectPr');
    expect(attr(sectPr, 'w')).toBe('11906');
    const tNodes = findDescendants(body, 't');
    expect(textContent(tNodes[0])).toBe('Hello & 세계 ');
  });

  it('distinguishes DOCX archives from HWPX archives and raw bytes', async () => {
    const hwpxFake = await writeZipEntries([
      { name: 'Contents/section0.xml', data: new TextEncoder().encode('<section/>') },
    ]);
    const docxFake = await writeZipEntries([
      { name: 'word/document.xml', data: new TextEncoder().encode('<w:document><w:body/></w:document>') },
    ]);
    expect(await isDocxBytes(hwpxFake)).toBe(false);
    expect(await isDocxBytes(docxFake)).toBe(true);
    expect(await isDocxBytes(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]))).toBe(false);
  });

  it('initializes blank DOCX documents with Word defaults', () => {
    const doc = createBlankDocument();
    const target = makeDocxTarget(doc);
    const info = createBlankDocxDocument(target, '새 문서.docx');
    expect(info.pageCount).toBe(1);
    expect(target.fileName).toBe('새 문서.docx');

    const pageDef = JSON.parse(doc.getPageDef(0)) as { marginLeft: number; marginTop: number };
    expect(pageDef.marginLeft).toBe(7200);
    expect(pageDef.marginTop).toBe(7200);

    const paraProps = JSON.parse(doc.getParaPropertiesAt(0, 0)) as { alignment: string; lineSpacing: number };
    expect(paraProps.alignment).toBe('left');
    expect(paraProps.lineSpacing).toBe(115);

    const charProps = JSON.parse(doc.getCharPropertiesAt(0, 0, 0)) as { fontFamily: string; fontSize: number };
    expect(charProps.fontFamily).toBe('맑은 고딕');
    expect(charProps.fontSize).toBe(1100);
  });

  it('round-trips formatted Korean/English runs, page breaks, merged tables, images, and page setup through WASM', async () => {
    const srcDoc = createBlankDocument();
    const fontIds = Array.from({ length: 7 }, (_, i) => srcDoc.findOrCreateFontIdForLang(i, '맑은 고딕'));
    srcDoc.setPageDef(0, JSON.stringify({
      width: 61200, height: 79200,
      marginLeft: 7200, marginRight: 7200, marginTop: 7200, marginBottom: 7200,
    }));

    srcDoc.insertText(0, 0, 0, '제목 Heading 한글');
    srcDoc.applyParaFormat(0, 0, JSON.stringify({ alignment: 'center', lineSpacing: 150 }));
    srcDoc.applyCharFormat(0, 0, 0, 2, JSON.stringify({
      fontIds, fontSize: 2000, bold: true, textColor: '#1f4e79',
    }));
    srcDoc.applyCharFormat(0, 0, 3, 10, JSON.stringify({
      fontIds, fontSize: 1200, italic: true, underline: true, strikethrough: true, shadeColor: '#ffff00',
    }));

    srcDoc.insertParagraph(0, 1);
    srcDoc.insertPageBreak(0, 0, srcDoc.getParagraphLength(0, 0));
    srcDoc.insertText(0, 1, 0, '둘째 쪽 본문');
    srcDoc.applyParaFormat(0, 1, JSON.stringify({ alignment: 'right' }));

    srcDoc.insertParagraph(0, 2);
    const png = makePng(8, 6);
    srcDoc.insertPicture(0, 2, 0, '[]', png, 9000, 6750, 8, 6, 'png', 'sample-pic');

    srcDoc.insertParagraph(0, 3);
    const tbl = JSON.parse(srcDoc.createTable(0, 3, 0, 2, 3)) as { paraIdx: number; controlIdx: number };
    srcDoc.mergeTableCells(0, tbl.paraIdx, tbl.controlIdx, 0, 0, 0, 1);
    const boxes = JSON.parse(srcDoc.getTableCellBboxes(0, tbl.paraIdx, tbl.controlIdx)) as Array<{
      cellIdx: number; row: number; col: number;
    }>;
    const headerCell = boxes.find((b) => b.row === 0 && b.col === 0)!;
    const secondCell = boxes.find((b) => b.row === 1 && b.col === 1)!;
    srcDoc.insertTextInCell(0, tbl.paraIdx, tbl.controlIdx, headerCell.cellIdx, 0, 0, '병합셀');
    srcDoc.splitParagraphInCell(0, tbl.paraIdx, tbl.controlIdx, headerCell.cellIdx, 0, 3);
    srcDoc.insertTextInCell(0, tbl.paraIdx, tbl.controlIdx, headerCell.cellIdx, 1, 0, '둘째줄');
    srcDoc.insertTextInCell(0, tbl.paraIdx, tbl.controlIdx, secondCell.cellIdx, 0, 0, 'CellVal');

    const srcBridge = { ...createBridgeLike(srcDoc), doc: srcDoc as unknown as Parameters<typeof exportWasmToDocx>[0] };
    const docxBytes = await exportWasmToDocx(srcBridge as unknown as Parameters<typeof exportWasmToDocx>[0]);
    expect(isZipBytes(docxBytes)).toBe(true);
    expect(await isDocxBytes(docxBytes)).toBe(true);

    const ir = await parseDocxBytes(docxBytes);
    expect(ir.pageSetup.widthHu).toBe(61200);
    expect(ir.pageSetup.marginLeftHu).toBe(7200);
    expect(ir.blocks.some((b) => b.kind === 'table')).toBe(true);

    const dstDoc = createBlankDocument();
    const dstTarget = makeDocxTarget(dstDoc);
    const loadedInfo = await loadDocxIntoWasm(dstTarget, docxBytes, 'roundtrip.docx');
    expect(loadedInfo.pageCount).toBeGreaterThanOrEqual(2);

    const p0Len = dstDoc.getParagraphLength(0, 0);
    expect(dstDoc.getTextRange(0, 0, 0, p0Len)).toBe('제목 Heading 한글');
    const p0Char0 = JSON.parse(dstDoc.getCharPropertiesAt(0, 0, 0)) as Record<string, unknown>;
    expect(p0Char0.bold).toBe(true);
    expect(p0Char0.fontSize).toBe(2000);
    expect(p0Char0.textColor).toBe('#1f4e79');

    const p0Char3 = JSON.parse(dstDoc.getCharPropertiesAt(0, 0, 3)) as Record<string, unknown>;
    expect(p0Char3.italic).toBe(true);
    expect(p0Char3.underline).toBe(true);
    expect(p0Char3.strikethrough).toBe(true);
    expect(p0Char3.shadeColor).toBe('#ffff00');

    const p0Para = JSON.parse(dstDoc.getParaPropertiesAt(0, 0)) as Record<string, unknown>;
    expect(p0Para.alignment).toBe('center');
    expect(p0Para.lineSpacing).toBe(150);

    const p1Len = dstDoc.getParagraphLength(0, 1);
    expect(dstDoc.getTextRange(0, 1, 0, p1Len)).toBe('둘째 쪽 본문');
    expect((JSON.parse(dstDoc.getParaPropertiesAt(0, 1)) as Record<string, unknown>).alignment).toBe('right');

    const allControls = [
      ...(JSON.parse(dstDoc.getPageControlLayout(0)).controls ?? []),
      ...(JSON.parse(dstDoc.getPageControlLayout(1)).controls ?? []),
    ] as Array<{ type: string; paraIdx: number; controlIdx: number }>;
    const imgCtrl = allControls.find((c) => c.type === 'image');
    const tblCtrl = allControls.find((c) => c.type === 'table');
    expect(imgCtrl).toBeDefined();
    expect(tblCtrl).toBeDefined();

    const loadedBoxes = JSON.parse(
      dstDoc.getTableCellBboxes(0, tblCtrl!.paraIdx, tblCtrl!.controlIdx),
    ) as Array<{ cellIdx: number; row: number; col: number; colSpan?: number }>;
    const loadedHeader = loadedBoxes.find((b) => b.row === 0 && b.col === 0)!;
    expect(loadedHeader.colSpan).toBe(2);
    expect(dstDoc.getCellParagraphCount(0, tblCtrl!.paraIdx, tblCtrl!.controlIdx, loadedHeader.cellIdx)).toBe(2);
    expect(dstDoc.getTextInCell(0, tblCtrl!.paraIdx, tblCtrl!.controlIdx, loadedHeader.cellIdx, 0, 0, 3)).toBe('병합셀');
    expect(dstDoc.getTextInCell(0, tblCtrl!.paraIdx, tblCtrl!.controlIdx, loadedHeader.cellIdx, 1, 0, 3)).toBe('둘째줄');
    const loadedSecond = loadedBoxes.find((b) => b.row === 1 && b.col === 1)!;
    expect(dstDoc.getTextInCell(0, tblCtrl!.paraIdx, tblCtrl!.controlIdx, loadedSecond.cellIdx, 0, 0, 7)).toBe('CellVal');
  });

  it('enforces strict ECMA-376 OOXML element order, package parts, DOS timestamps, bullets, multi-run cells, and trailing paragraph after tables', async () => {
    const srcDoc = createBlankDocument();
    try {
      const fontIds = Array.from({ length: 7 }, (_, i) => srcDoc.findOrCreateFontIdForLang(i, '맑은 고딕'));

      srcDoc.insertText(0, 0, 0, 'Styled Header');
      srcDoc.applyParaFormat(0, 0, JSON.stringify({ alignment: 'center', lineSpacing: 140 }));
      srcDoc.applyCharFormat(0, 0, 0, 13, JSON.stringify({
        fontIds,
        fontSize: 1600,
        bold: true,
        italic: true,
        underline: true,
        strikethrough: true,
        textColor: '#1b365d',
        shadeColor: '#ffff00',
      }));

      srcDoc.insertParagraph(0, 1);
      srcDoc.insertText(0, 1, 0, 'Bullet Item');
      const bulletId = srcDoc.ensureDefaultBullet('●');
      srcDoc.applyParaFormat(0, 1, JSON.stringify({ headType: 'Bullet', numberingId: bulletId, paraLevel: 1 }));

      srcDoc.insertParagraph(0, 2);
      srcDoc.insertText(0, 2, 0, 'Numbered Item');
      srcDoc.applyParaFormat(0, 2, JSON.stringify({ headType: 'Number', numberingId: 1, paraLevel: 0 }));

      srcDoc.insertParagraph(0, 3);
      srcDoc.insertPicture(0, 3, 0, '[]', makePng(4, 4), 6000, 6000, 4, 4, 'png', 'pic');

      srcDoc.insertParagraph(0, 4);
      const tbl = JSON.parse(srcDoc.createTable(0, 4, 0, 2, 2)) as { paraIdx: number; controlIdx: number };
      const boxes = JSON.parse(srcDoc.getTableCellBboxes(0, tbl.paraIdx, tbl.controlIdx)) as Array<{
        cellIdx: number; row: number; col: number;
      }>;
      const cell00 = boxes.find((b) => b.row === 0 && b.col === 0)!.cellIdx;
      srcDoc.setCellProperties(
        0,
        tbl.paraIdx,
        tbl.controlIdx,
        cell00,
        JSON.stringify({ fillType: 'solid', fillColor: '#e8f5e9', verticalAlign: 1, isHeader: true }),
      );
      srcDoc.insertTextInCell(0, tbl.paraIdx, tbl.controlIdx, cell00, 0, 0, 'BoldPlain');
      srcDoc.applyCharFormatInCell(0, tbl.paraIdx, tbl.controlIdx, cell00, 0, 0, 4, JSON.stringify({ bold: true }));
      srcDoc.applyCharFormatInCell(0, tbl.paraIdx, tbl.controlIdx, cell00, 0, 4, 9, JSON.stringify({ italic: true }));

      const bridge = { ...createBridgeLike(srcDoc), doc: srcDoc as unknown as Parameters<typeof exportWasmToDocx>[0] };
      const docxBytes = await exportWasmToDocx(bridge as unknown as Parameters<typeof exportWasmToDocx>[0]);

      // Verify valid non-zero DOS modDate in ZIP header (bytes 12..13 little-endian)
      const view = new DataView(docxBytes.buffer, docxBytes.byteOffset, docxBytes.byteLength);
      expect(view.getUint16(12, true)).toBe(0x5421);

      const entries = await readZipEntries(docxBytes);
      for (const requiredPart of [
        '[Content_Types].xml',
        '_rels/.rels',
        'word/document.xml',
        'word/_rels/document.xml.rels',
        'word/styles.xml',
        'word/settings.xml',
        'word/numbering.xml',
        'docProps/core.xml',
        'docProps/app.xml',
      ]) {
        expect(entries.has(requiredPart), `missing OPC part ${requiredPart}`).toBe(true);
      }

      const contentTypesXml = new TextDecoder().decode(entries.get('[Content_Types].xml'));
      expect(contentTypesXml).toContain('PartName="/word/settings.xml"');
      expect(contentTypesXml).toContain('PartName="/word/numbering.xml"');
      expect(contentTypesXml).toContain('PartName="/docProps/core.xml"');

      const docRoot = parseXml(new TextDecoder().decode(entries.get('word/document.xml')));
      const body = firstChild(docRoot, 'body')!;
      const bodyChildren = childElements(body);
      expect(bodyChildren.length).toBeGreaterThanOrEqual(3);
      expect(bodyChildren[bodyChildren.length - 1].local).toBe('sectPr');
      expect(bodyChildren[bodyChildren.length - 2].local).toBe('p');

      const assertOrder = (el: XmlElement, order: string[], label: string) => {
        const indices = childElements(el)
          .map((c) => order.indexOf(c.local))
          .filter((idx) => idx >= 0);
        for (let i = 1; i < indices.length; i += 1) {
          expect(indices[i], `${label} ECMA-376 order violation`).toBeGreaterThanOrEqual(indices[i - 1]);
        }
      };

      const rPrOrder = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'color', 'sz', 'szCs', 'highlight', 'u', 'vertAlign'];
      const pPrOrder = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'widowControl', 'numPr', 'pBdr', 'shd', 'tabs', 'spacing', 'ind', 'jc', 'outlineLvl'];
      const tblPrOrder = ['tblStyle', 'tblW', 'jc', 'tblBorders', 'shd', 'tblLayout', 'tblCellMar', 'tblLook'];
      const tcPrOrder = ['tcW', 'gridSpan', 'vMerge', 'tcBorders', 'shd', 'tcMar', 'vAlign'];
      const inlineOrder = ['extent', 'effectExtent', 'docPr', 'cNvGraphicFramePr', 'graphic'];

      for (const node of findDescendants(body, 'rPr')) assertOrder(node, rPrOrder, 'rPr');
      for (const node of findDescendants(body, 'pPr')) assertOrder(node, pPrOrder, 'pPr');
      for (const node of findDescendants(body, 'tblPr')) assertOrder(node, tblPrOrder, 'tblPr');
      for (const node of findDescendants(body, 'tcPr')) assertOrder(node, tcPrOrder, 'tcPr');
      for (const node of findDescendants(body, 'inline')) assertOrder(node, inlineOrder, 'inline');

      const docText = new TextDecoder().decode(entries.get('word/document.xml'));
      expect(docText).toContain('<w:trPr><w:tblHeader/></w:trPr>');
      expect(docText).toContain('<w:shd w:val="clear" w:color="auto" w:fill="E8F5E9"/>');
      expect(docText).toContain('<w:vAlign w:val="center"/>');
      expect(docText).toContain('<w:tcW ');
      expect(docText).toContain('Bold');
      expect(docText).toContain('Plain');

      const stylesDoc = parseXml(new TextDecoder().decode(entries.get('word/styles.xml')));
      for (const node of findDescendants(stylesDoc, 'rPr')) assertOrder(node, rPrOrder, 'styles rPr');
      for (const node of findDescendants(stylesDoc, 'pPr')) assertOrder(node, pPrOrder, 'styles pPr');

      const dstDoc = createBlankDocument();
      try {
        await loadDocxIntoWasm(makeDocxTarget(dstDoc), docxBytes, 'strict.docx');
        const bulletPara = JSON.parse(dstDoc.getParaPropertiesAt(0, 1)) as { headType?: string; paraLevel?: number };
        const numPara = JSON.parse(dstDoc.getParaPropertiesAt(0, 2)) as { headType?: string };
        expect(bulletPara.headType).toBe('Bullet');
        expect(numPara.headType).toBe('Number');

        const dstControls = JSON.parse(dstDoc.getPageControlLayout(0)).controls as Array<{
          type: string; paraIdx: number; controlIdx: number;
        }>;
        const dstTbl = dstControls.find((c) => c.type === 'table')!;
        const dstBoxes = JSON.parse(dstDoc.getTableCellBboxes(0, dstTbl.paraIdx, dstTbl.controlIdx)) as Array<{
          cellIdx: number; row: number; col: number;
        }>;
        const dstCell00 = dstBoxes.find((b) => b.row === 0 && b.col === 0)!.cellIdx;
        expect(dstDoc.getTextInCell(0, dstTbl.paraIdx, dstTbl.controlIdx, dstCell00, 0, 0, 20)).toBe('BoldPlain');
        const dstCellProps = JSON.parse(
          dstDoc.getCellProperties(0, dstTbl.paraIdx, dstTbl.controlIdx, dstCell00),
        ) as { fillType?: string; fillColor?: string };
        expect(dstCellProps.fillType).toBe('solid');
        expect(dstCellProps.fillColor?.toLowerCase()).toBe('#e8f5e9');
      } finally {
        dstDoc.free();
      }
    } finally {
      srcDoc.free();
    }
  });

  it('produces compatible native HWP (OLE2) and HWPX (OWPML ZIP) documents including lists and side-sheet tables', async () => {
    const doc = createBlankDocument();
    try {
      doc.insertText(0, 0, 0, '공식 한글 HWP/HWPX 호환 검증');
      doc.insertParagraph(0, 1);
      doc.insertText(0, 1, 0, '글머리 항목');
      const bulletId = doc.ensureDefaultBullet('●');
      doc.applyParaFormat(0, 1, JSON.stringify({ headType: 'Bullet', numberingId: bulletId, paraLevel: 0 }));

      const sheet = createEmptySheet('표', 's1');
      sheet.cells['0:0'] = { raw: '구분', value: '구분', style: { bold: true, bg: '#E8F5E9', hAlign: 'center' } };
      sheet.cells['0:1'] = { raw: '합계', value: '합계', style: { bold: true, bg: '#E8F5E9', hAlign: 'center' } };
      sheet.cells['1:0'] = { raw: 'Q1', value: 'Q1' };
      sheet.cells['1:1'] = { raw: '=100+250', value: null, style: { bold: true, bg: '#F1F5F9' } };
      const wb = createWorkbook('Table.xlsx', [sheet]);
      const snap = buildSheetTableSnapshot(wb, 0, 2, 2, { headerRow: true });
      const inserted = insertSheetTableIntoDocument(
        doc,
        { getPosition: () => ({ sectionIndex: 0, paragraphIndex: 1, charOffset: doc.getParagraphLength(0, 1) }) },
        snap,
      );
      expect(inserted.ok).toBe(true);

      const hwpBytes = doc.exportHwp();
      expect(Array.from(hwpBytes.slice(0, 8))).toEqual([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);

      const hwpxBytes = doc.exportHwpx();
      expect(isZipBytes(hwpxBytes)).toBe(true);
      const hwpxEntries = await readZipEntries(hwpxBytes);
      expect(hwpxEntries.has('mimetype')).toBe(true);
      expect(hwpxEntries.has('Contents/header.xml')).toBe(true);
      expect(hwpxEntries.has('Contents/section0.xml')).toBe(true);
      const sectionXml = new TextDecoder().decode(hwpxEntries.get('Contents/section0.xml'));
      expect(sectionXml).toContain('공식 한글');
      expect(sectionXml).toContain('350');

      const reloadedHwpx = new HwpDocument(hwpxBytes);
      try {
        expect(reloadedHwpx.getSourceFormat()).toBe('hwpx');
        expect(reloadedHwpx.pageCount()).toBeGreaterThanOrEqual(1);
        expect(reloadedHwpx.getTextRange(0, 0, 0, reloadedHwpx.getParagraphLength(0, 0))).toContain('공식 한글');
      } finally {
        reloadedHwpx.free();
      }
    } finally {
      doc.free();
    }
  });
});
