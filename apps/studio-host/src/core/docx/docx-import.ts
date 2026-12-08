import type { DocumentInfo } from '@/upstream/core';
import { isZipBytes, readZipEntries } from './zip';
import {
  DEFAULT_DOCX_PAGE_SETUP,
  type DocxDocument,
  type DocxParagraph,
  type DocxParagraphStyle,
  type DocxRunStyle,
  type DocxTable,
} from './docx-model';
import { parseDocxBytes } from './docx-parse';

export { parseDocxBytes };

export interface DocxWasmTarget {
  fileName?: string;
  doc?: DocxWasmNativeDoc;
  createNewDocument(): DocumentInfo;
  getDocumentInfo(): DocumentInfo;
}

export interface DocxWasmNativeDoc {
  setFileName?(name: string): void;
  setPageDef(sec: number, json: string): string;
  getParagraphCount(sec: number): number;
  getParagraphLength(sec: number, para: number): number;
  insertParagraph(sec: number, para: number): string;
  insertPageBreak(sec: number, para: number, charOffset: number): string;
  insertText(sec: number, para: number, charOffset: number, text: string): string;
  applyParaFormat(sec: number, para: number, propsJson: string): string;
  applyCharFormat(sec: number, para: number, start: number, end: number, propsJson: string): string;
  findOrCreateFontIdForLang?(lang: number, fontName: string): number;
  insertPicture(
    sec: number,
    para: number,
    charOffset: number,
    cellPathJson: string,
    imageData: Uint8Array,
    width: number,
    height: number,
    natWidthPx: number,
    natHeightPx: number,
    extension: string,
    description: string,
  ): string;
  createTable(sec: number, para: number, charOffset: number, rows: number, cols: number): string;
  mergeTableCells(
    sec: number,
    parentPara: number,
    controlIdx: number,
    startRow: number,
    startCol: number,
    endRow: number,
    endCol: number,
  ): string;
  getTableCellBboxes(sec: number, parentPara: number, controlIdx: number): string;
  insertTextInCell(
    sec: number,
    parentPara: number,
    controlIdx: number,
    cellIdx: number,
    cellPara: number,
    charOffset: number,
    text: string,
  ): string;
  splitParagraphInCell(
    sec: number,
    parentPara: number,
    controlIdx: number,
    cellIdx: number,
    cellPara: number,
    charOffset: number,
  ): string;
  applyParaFormatInCell(
    sec: number,
    parentPara: number,
    controlIdx: number,
    cellIdx: number,
    cellPara: number,
    propsJson: string,
  ): string;
  applyCharFormatInCell(
    sec: number,
    parentPara: number,
    controlIdx: number,
    cellIdx: number,
    cellPara: number,
    start: number,
    end: number,
    propsJson: string,
  ): string;
  ensureDefaultBullet?(bulletChar: string): number;
  setCellProperties?(sec: number, parentPara: number, controlIdx: number, cellIdx: number, json: string): string;
}

export async function isDocxBytes(bytes: Uint8Array): Promise<boolean> {
  if (!isZipBytes(bytes)) return false;
  try {
    const entries = await readZipEntries(bytes);
    return entries.has('word/document.xml');
  } catch {
    return false;
  }
}

function nativeDocOf(wasm: DocxWasmTarget): DocxWasmNativeDoc {
  const candidate = wasm as unknown as {
    borrowDocumentHandle?: () => DocxWasmNativeDoc | null;
    doc?: DocxWasmNativeDoc;
  };
  return candidate.borrowDocumentHandle?.() ?? candidate.doc ?? (wasm as unknown as DocxWasmNativeDoc);
}

function buildCharFormatPayload(doc: DocxWasmNativeDoc, style: DocxRunStyle): Record<string, unknown> {
  const payload: Record<string, unknown> = {};
  if (style.fontFamily && typeof doc.findOrCreateFontIdForLang === 'function') {
    payload.fontIds = Array.from({ length: 7 }, (_, i) => doc.findOrCreateFontIdForLang!(i, style.fontFamily!));
  }
  if (style.fontSizeHu && style.fontSizeHu > 0) payload.fontSize = Math.round(style.fontSizeHu);
  if (style.bold !== undefined) payload.bold = style.bold;
  if (style.italic !== undefined) payload.italic = style.italic;
  if (style.underline !== undefined) payload.underline = style.underline;
  if (style.strikethrough !== undefined) payload.strikethrough = style.strikethrough;
  if (style.textColor) payload.textColor = style.textColor;
  if (style.highlightColor) payload.shadeColor = style.highlightColor;
  if (style.superscript !== undefined) payload.superscript = style.superscript;
  if (style.subscript !== undefined) payload.subscript = style.subscript;
  return payload;
}

function buildParaFormatPayload(doc: DocxWasmNativeDoc, style: DocxParagraphStyle): Record<string, unknown> {
  const payload: Record<string, unknown> = {};
  if (style.alignment) payload.alignment = style.alignment;
  if (style.lineSpacingPercent && style.lineSpacingPercent > 0) {
    payload.lineSpacing = Math.round(style.lineSpacingPercent);
  }
  if (style.spacingBeforeHu !== undefined) payload.spacingBefore = Math.round(style.spacingBeforeHu);
  if (style.spacingAfterHu !== undefined) payload.spacingAfter = Math.round(style.spacingAfterHu);
  if (style.marginLeftHu !== undefined) payload.marginLeft = Math.round(style.marginLeftHu * 2);
  if (style.marginRightHu !== undefined) payload.marginRight = Math.round(style.marginRightHu * 2);
  if (style.indentHu !== undefined) payload.indent = Math.round(style.indentHu * 2);
  if (style.listType === 'bullet') {
    payload.headType = 'Bullet';
    payload.numberingId = typeof doc.ensureDefaultBullet === 'function' ? doc.ensureDefaultBullet('●') : 1;
    payload.paraLevel = Math.max(0, Math.min(6, Math.trunc(style.listLevel ?? 0)));
  } else if (style.listType === 'number') {
    payload.headType = 'Number';
    payload.numberingId = 1;
    payload.paraLevel = Math.max(0, Math.min(6, Math.trunc(style.listLevel ?? 0)));
  }
  return payload;
}

function populateParagraph(
  doc: DocxWasmNativeDoc,
  paraIdx: number,
  paragraph: DocxParagraph,
): void {
  const paraProps = buildParaFormatPayload(doc, paragraph.style);
  if (Object.keys(paraProps).length > 0) {
    doc.applyParaFormat(0, paraIdx, JSON.stringify(paraProps));
  }

  let charCursor = 0;
  for (const run of paragraph.runs) {
    if (run.image) {
      const img = run.image;
      doc.insertPicture(
        0,
        paraIdx,
        charCursor,
        '[]',
        img.bytes,
        img.widthHu,
        img.heightHu,
        img.natWidthPx,
        img.natHeightPx,
        img.ext,
        img.alt,
      );
      charCursor = doc.getParagraphLength(0, paraIdx);
    }
    if (run.text.length > 0) {
      doc.insertText(0, paraIdx, charCursor, run.text);
      const endOffset = charCursor + run.text.length;
      const charProps = buildCharFormatPayload(doc, run.style);
      if (Object.keys(charProps).length > 0) {
        doc.applyCharFormat(0, paraIdx, charCursor, endOffset, JSON.stringify(charProps));
      }
      charCursor = endOffset;
    }
  }
}

function populateTable(
  doc: DocxWasmNativeDoc,
  anchorParaIdx: number,
  table: DocxTable,
): number {
  const rowCount = table.rows.length;
  const colCount = Math.max(0, ...table.rows.map((row) => row.cells.length));
  if (rowCount === 0 || colCount === 0) return anchorParaIdx + 1;

  const created = JSON.parse(doc.createTable(0, anchorParaIdx, 0, rowCount, colCount)) as {
    ok?: boolean;
    paraIdx?: number;
    controlIdx?: number;
  };
  const tablePara = created.paraIdx ?? anchorParaIdx;
  const ci = created.controlIdx ?? 0;

  for (let r = 0; r < rowCount; r += 1) {
    const row = table.rows[r];
    for (let c = 0; c < row.cells.length; c += 1) {
      const cell = row.cells[c];
      if (cell.mergedSkip || (cell.colSpan <= 1 && cell.rowSpan <= 1)) continue;
      const endRow = Math.min(rowCount - 1, r + cell.rowSpan - 1);
      const endCol = Math.min(colCount - 1, c + cell.colSpan - 1);
      doc.mergeTableCells(0, tablePara, ci, r, c, endRow, endCol);
    }
  }

  const bboxes = JSON.parse(doc.getTableCellBboxes(0, tablePara, ci)) as Array<{
    cellIdx: number;
    row: number;
    col: number;
  }>;
  const cellIndexAt = new Map<string, number>();
  for (const box of bboxes) cellIndexAt.set(`${box.row}:${box.col}`, box.cellIdx);

  for (let r = 0; r < rowCount; r += 1) {
    const row = table.rows[r];
    for (let c = 0; c < row.cells.length; c += 1) {
      const cell = row.cells[c];
      if (cell.mergedSkip) continue;
      const cellIdx = cellIndexAt.get(`${r}:${c}`);
      if (cellIdx === undefined) continue;

      const cellPropsPayload: Record<string, unknown> = {};
      if (cell.fillColor) {
        cellPropsPayload.fillType = 'solid';
        cellPropsPayload.fillColor = cell.fillColor;
      }
      if (cell.verticalAlign) {
        cellPropsPayload.verticalAlign =
          cell.verticalAlign === 'top' ? 0 : cell.verticalAlign === 'center' ? 1 : 2;
      }
      if (Object.keys(cellPropsPayload).length > 0 && typeof doc.setCellProperties === 'function') {
        doc.setCellProperties(0, tablePara, ci, cellIdx, JSON.stringify(cellPropsPayload));
      }

      for (let p = 0; p < cell.paragraphs.length; p += 1) {
        if (p > 0) {
          const prevTextLen = cell.paragraphs[p - 1].runs.map((it) => it.text).join('').length;
          doc.splitParagraphInCell(0, tablePara, ci, cellIdx, p - 1, prevTextLen);
        }
        const cellPara = cell.paragraphs[p];
        const cellParaProps = buildParaFormatPayload(doc, cellPara.style);
        if (Object.keys(cellParaProps).length > 0) {
          doc.applyParaFormatInCell(0, tablePara, ci, cellIdx, p, JSON.stringify(cellParaProps));
        }
        let cellOffset = 0;
        for (const run of cellPara.runs) {
          if (!run.text) continue;
          doc.insertTextInCell(0, tablePara, ci, cellIdx, p, cellOffset, run.text);
          const charProps = buildCharFormatPayload(doc, run.style);
          if (Object.keys(charProps).length > 0) {
            doc.applyCharFormatInCell(
              0,
              tablePara,
              ci,
              cellIdx,
              p,
              cellOffset,
              cellOffset + run.text.length,
              JSON.stringify(charProps),
            );
          }
          cellOffset += run.text.length;
        }
      }
    }
  }

  return tablePara + 1;
}

export function hydrateDocxDocumentIntoWasm(
  wasm: DocxWasmTarget,
  parsed: DocxDocument,
  fileName: string,
): DocumentInfo {
  wasm.createNewDocument();
  const doc = nativeDocOf(wasm);
  doc.setFileName?.(fileName);
  wasm.fileName = fileName;

  const { pageSetup } = parsed;
  doc.setPageDef(
    0,
    JSON.stringify({
      width: pageSetup.widthHu,
      height: pageSetup.heightHu,
      marginLeft: pageSetup.marginLeftHu,
      marginRight: pageSetup.marginRightHu,
      marginTop: pageSetup.marginTopHu,
      marginBottom: pageSetup.marginBottomHu,
      marginHeader: pageSetup.marginHeaderHu,
      marginFooter: pageSetup.marginFooterHu,
      landscape: pageSetup.landscape,
    }),
  );

  let nextParaIdx = 0;
  for (const block of parsed.blocks) {
    if (block.kind === 'paragraph') {
      if (nextParaIdx > 0) {
        if (block.style.pageBreakBefore) {
          const prevPara = nextParaIdx - 1;
          const prevLen = doc.getParagraphLength(0, prevPara);
          doc.insertPageBreak(0, prevPara, prevLen);
        } else if (nextParaIdx >= doc.getParagraphCount(0)) {
          doc.insertParagraph(0, nextParaIdx);
        }
      }
      populateParagraph(doc, nextParaIdx, block);
      nextParaIdx += 1;
    } else {
      if (nextParaIdx > 0 && nextParaIdx >= doc.getParagraphCount(0)) {
        doc.insertParagraph(0, nextParaIdx);
      }
      nextParaIdx = populateTable(doc, nextParaIdx, block);
    }
  }

  return wasm.getDocumentInfo();
}

export async function loadDocxIntoWasm(
  wasm: DocxWasmTarget,
  bytes: Uint8Array,
  fileName: string,
): Promise<DocumentInfo> {
  const parsed = await parseDocxBytes(bytes);
  return hydrateDocxDocumentIntoWasm(wasm, parsed, fileName);
}

export function createBlankDocxDocument(
  wasm: DocxWasmTarget,
  fileName: string,
): DocumentInfo {
  const info = wasm.createNewDocument();
  const doc = nativeDocOf(wasm);
  doc.setFileName?.(fileName);
  wasm.fileName = fileName;

  doc.setPageDef(
    0,
    JSON.stringify({
      width: DEFAULT_DOCX_PAGE_SETUP.widthHu,
      height: DEFAULT_DOCX_PAGE_SETUP.heightHu,
      marginLeft: DEFAULT_DOCX_PAGE_SETUP.marginLeftHu,
      marginRight: DEFAULT_DOCX_PAGE_SETUP.marginRightHu,
      marginTop: DEFAULT_DOCX_PAGE_SETUP.marginTopHu,
      marginBottom: DEFAULT_DOCX_PAGE_SETUP.marginBottomHu,
      marginHeader: DEFAULT_DOCX_PAGE_SETUP.marginHeaderHu,
      marginFooter: DEFAULT_DOCX_PAGE_SETUP.marginFooterHu,
      landscape: false,
    }),
  );

  doc.applyParaFormat(0, 0, JSON.stringify({ alignment: 'left', lineSpacing: 115 }));
  const charProps = buildCharFormatPayload(doc, { fontFamily: '맑은 고딕', fontSizeHu: 1100 });
  if (Object.keys(charProps).length > 0) {
    doc.applyCharFormat(0, 0, 0, 0, JSON.stringify(charProps));
  }

  return wasm.getDocumentInfo?.() ?? info;
}
