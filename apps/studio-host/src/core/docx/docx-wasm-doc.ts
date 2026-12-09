import type { DocumentInfo } from '@/upstream/core';

export interface DocxWasmTarget {
  fileName?: string;
  doc?: DocxWasmNativeDoc;
  createNewDocument(): DocumentInfo;
  getDocumentInfo(): DocumentInfo;
}

/** The slice of the engine document the DOCX importer drives. All offsets are Unicode code points. */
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
  setPictureProperties?(sec: number, para: number, controlIdx: number, propsJson: string): string;
  /** raw text position of every control of a paragraph (JSON number array) */
  getControlTextPositions?(sec: number, para: number): string;
  /**
   * Suspend pagination while a document is built command by command; `endBatch` paginates once. Without it every
   * insert re-lays-out the whole section and importing n paragraphs costs O(n^2).
   */
  beginBatch?(): string;
  endBatch?(): string;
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

export function nativeDocOf(wasm: DocxWasmTarget): DocxWasmNativeDoc {
  const candidate = wasm as unknown as {
    borrowDocumentHandle?: () => DocxWasmNativeDoc | null;
    doc?: DocxWasmNativeDoc;
  };
  return candidate.borrowDocumentHandle?.() ?? candidate.doc ?? (wasm as unknown as DocxWasmNativeDoc);
}
