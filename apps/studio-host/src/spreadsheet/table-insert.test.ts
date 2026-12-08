import { describe, expect, it } from 'vitest';
import { exportWasmToDocx } from '../core/docx/docx-export';
import { readZipEntries } from '../core/docx/zip';
import { createBlankDocument, loadRhwp } from '../test-support/real-rhwp';
import { createEmptySheet, createWorkbook } from './engine/workbook-model';
import { buildSheetTableSnapshot, insertSheetTableIntoDocument } from './table-insert';

const decoder = new TextDecoder('utf-8');

describe('Spreadsheet table builder WASM insertion', () => {
  it('evaluates formulas, clamps merges, and preserves cell styling in snapshot', () => {
    const sheet = createEmptySheet('Sheet1', 's1');
    sheet.cells['0:0'] = { raw: '항목', value: '항목', style: { bold: true, bg: '#E8F5E9', hAlign: 'center' } };
    sheet.cells['0:1'] = { raw: '1분기', value: '1분기', style: { bold: true, bg: '#E8F5E9', hAlign: 'center' } };
    sheet.cells['0:2'] = { raw: '합계', value: '합계', style: { bold: true, bg: '#E8F5E9', hAlign: 'center' } };
    sheet.cells['1:0'] = { raw: '매출', value: '매출' };
    sheet.cells['1:1'] = { raw: '1200', value: 1200 };
    sheet.cells['1:2'] = { raw: '=B2*2', value: null, style: { bold: true, bg: '#F1F5F9' } };
    sheet.merges.push({ startRow: 0, startCol: 0, endRow: 0, endCol: 1 });
    sheet.merges.push({ startRow: 0, startCol: 4, endRow: 0, endCol: 5 });

    const wb = createWorkbook('Table.xlsx', [sheet]);
    const snap = buildSheetTableSnapshot(wb, 0, 2, 3, { headerRow: true });

    expect(snap.rows).toBe(2);
    expect(snap.cols).toBe(3);
    expect(snap.merges).toEqual([{ startRow: 0, startCol: 0, endRow: 0, endCol: 1 }]);
    expect(snap.cells[0][0]).toMatchObject({ text: '항목', bold: true, bg: '#e8f5e9', isHeader: true });
    expect(snap.cells[1][1]).toMatchObject({ text: '1200', hAlign: 'right' });
    expect(snap.cells[1][2]).toMatchObject({ text: '2400', bold: true, bg: '#f1f5f9' });
  });

  it('inserts spreadsheet snapshot into existing rhwp WASM document without clobbering existing text and exports to DOCX with shading', async () => {
    await loadRhwp();
    const doc = createBlankDocument();
    try {
      doc.insertText(0, 0, 0, '기존 문단 내용');

      const sheet = createEmptySheet('표', 'ts');
      sheet.cells['0:0'] = { raw: '구분', value: '구분', style: { bold: true, bg: '#E8F5E9', hAlign: 'center' } };
      sheet.cells['0:1'] = { raw: '금액', value: '금액', style: { bold: true, bg: '#E8F5E9', hAlign: 'center' } };
      sheet.cells['1:0'] = { raw: '합계', value: '합계', style: { bold: true, bg: '#F1F5F9' } };
      sheet.cells['1:1'] = { raw: '=100+250', value: null, style: { bold: true, bg: '#F1F5F9' } };
      const wb = createWorkbook('Side.xlsx', [sheet]);
      const snap = buildSheetTableSnapshot(wb, 0, 2, 2, { headerRow: true });

      const result = insertSheetTableIntoDocument(
        doc,
        {
          getPosition: () => ({ sectionIndex: 0, paragraphIndex: 0, charOffset: doc.getParagraphLength(0, 0) }),
        },
        snap,
      );

      expect(result.ok).toBe(true);
      expect(typeof result.paraIdx).toBe('number');
      expect(doc.getTextRange(0, 0, 0, doc.getParagraphLength(0, 0))).toContain('기존 문단 내용');

      const bboxes = JSON.parse(doc.getTableCellBboxes(0, result.paraIdx!, result.controlIdx ?? 0)) as Array<{
        cellIdx: number;
        row: number;
        col: number;
      }>;
      expect(bboxes).toHaveLength(4);
      const cellMap = new Map(bboxes.map((b) => [`${b.row}:${b.col}`, b.cellIdx]));

      const headerIdx = cellMap.get('0:0')!;
      expect(doc.getTextInCell(0, result.paraIdx!, 0, headerIdx, 0, 0, 20)).toBe('구분');
      const headerProps = JSON.parse(doc.getCellProperties(0, result.paraIdx!, 0, headerIdx)) as {
        fillType?: string;
        fillColor?: string;
      };
      expect(headerProps.fillType).toBe('solid');
      expect(headerProps.fillColor?.toLowerCase()).toBe('#e8f5e9');

      const formulaCellIdx = cellMap.get('1:1')!;
      expect(doc.getTextInCell(0, result.paraIdx!, 0, formulaCellIdx, 0, 0, 20)).toBe('350');

      const docxBytes = await exportWasmToDocx({
        doc: doc as unknown as Parameters<typeof exportWasmToDocx>[0]['doc'],
        pageCount: doc.pageCount(),
        getSectionCount: () => doc.getSectionCount(),
        getParagraphCount: (s) => doc.getParagraphCount(s),
        getParagraphLength: (s, p) => doc.getParagraphLength(s, p),
        getTextRange: (s, p, st, c) => doc.getTextRange(s, p, st, c),
        getCharShapeRuns: (s, p, st, en) => doc.getCharShapeRuns(s, p, st, en),
        getCharPropertiesAt: (s, p, o) => doc.getCharPropertiesAt(s, p, o),
        getParaPropertiesAt: (s, p) => doc.getParaPropertiesAt(s, p),
        getPageDef: (s) => doc.getPageDef(s),
        getPageControlLayout: (p) => doc.getPageControlLayout(p),
        getPictureProperties: (s, p, ci) => doc.getPictureProperties(s, p, ci),
        getControlImageData: (s, p, cp, ci) => doc.getControlImageData(s, p, cp, ci),
        getControlImageMime: (s, p, cp, ci) => doc.getControlImageMime(s, p, cp, ci),
        getTableCellBboxes: (s, p, ci) => doc.getTableCellBboxes(s, p, ci),
        getCellProperties: (s, p, ci, cellIdx) => doc.getCellProperties(s, p, ci, cellIdx),
        getCellParagraphCount: (s, p, ci, cellIdx) => doc.getCellParagraphCount(s, p, ci, cellIdx),
        getCellParagraphLength: (s, p, ci, cellIdx, cp) => doc.getCellParagraphLength(s, p, ci, cellIdx, cp),
        getTextInCell: (s, p, ci, cellIdx, cp, st, c) => doc.getTextInCell(s, p, ci, cellIdx, cp, st, c),
        getCellParaPropertiesAt: (s, p, ci, cellIdx, cp) => doc.getCellParaPropertiesAt(s, p, ci, cellIdx, cp),
        getCellCharPropertiesAt: (s, p, ci, cellIdx, cp, o) => doc.getCellCharPropertiesAt(s, p, ci, cellIdx, cp, o),
      });
      const zip = await readZipEntries(docxBytes);
      const xml = decoder.decode(zip.get('word/document.xml'));
      expect(xml).toContain('기존 문단 내용');
      expect(xml).toContain('350');
      expect(xml).toContain('E8F5E9');
    } finally {
      doc.free();
    }
  });
});
