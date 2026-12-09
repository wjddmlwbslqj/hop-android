import type { DocumentInfo } from '@/upstream/core';
import { isZipBytes, readZipEntries } from './zip';
import { DEFAULT_DOCX_PAGE_SETUP, type DocxDocument } from './docx-model';
import { parseDocxBytes } from './docx-parse';
import { buildCharFormatPayload, createImportFormatContext } from './docx-import-format';
import { populateParagraph, type ParaImportState } from './docx-import-paragraph';
import { populateTable } from './docx-import-table';
import { nativeDocOf, type DocxWasmNativeDoc, type DocxWasmTarget } from './docx-wasm-doc';

export { parseDocxBytes };
export type { DocxWasmNativeDoc, DocxWasmTarget };

export async function isDocxBytes(bytes: Uint8Array): Promise<boolean> {
  if (!isZipBytes(bytes)) return false;
  try {
    const entries = await readZipEntries(bytes);
    return entries.has('word/document.xml');
  } catch {
    return false;
  }
}

function pageDefJson(setup: DocxDocument['pageSetup']): string {
  return JSON.stringify({
    width: setup.widthHu,
    height: setup.heightHu,
    marginLeft: setup.marginLeftHu,
    marginRight: setup.marginRightHu,
    marginTop: setup.marginTopHu,
    marginBottom: setup.marginBottomHu,
    marginHeader: setup.marginHeaderHu,
    marginFooter: setup.marginFooterHu,
    landscape: setup.landscape,
  });
}

function populateBlocks(doc: DocxWasmNativeDoc, parsed: DocxDocument): void {
  const ctx = createImportFormatContext(doc, parsed.defaults);
  const state: ParaImportState = { inheritedParaKey: null };
  let nextParaIdx = 0;
  for (const block of parsed.blocks) {
    if (block.kind === 'paragraph') {
      if (nextParaIdx > 0) {
        if (block.style.pageBreakBefore) {
          const prevPara = nextParaIdx - 1;
          doc.insertPageBreak(0, prevPara, doc.getParagraphLength(0, prevPara));
          state.inheritedParaKey = null;
        } else if (nextParaIdx >= doc.getParagraphCount(0)) {
          doc.insertParagraph(0, nextParaIdx);
        }
      }
      populateParagraph(ctx, nextParaIdx, block, state);
      nextParaIdx += 1;
    } else {
      if (nextParaIdx > 0 && nextParaIdx >= doc.getParagraphCount(0)) {
        doc.insertParagraph(0, nextParaIdx);
      }
      nextParaIdx = populateTable(ctx, nextParaIdx, block);
      state.inheritedParaKey = null;
    }
  }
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
  doc.setPageDef(0, pageDefJson(parsed.pageSetup));

  // Building the document one command at a time re-lays-out the whole section after every command (O(n^2) for n
  // paragraphs); in batch mode the engine only paginates once, at endBatch.
  const batched = typeof doc.beginBatch === 'function' && typeof doc.endBatch === 'function';
  if (batched) doc.beginBatch!();
  try {
    populateBlocks(doc, parsed);
  } finally {
    if (batched) doc.endBatch!();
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
  const charProps = buildCharFormatPayload(createImportFormatContext(doc), { fontFamily: '맑은 고딕', fontSizeHu: 1100 });
  doc.applyCharFormat(0, 0, 0, 0, JSON.stringify(charProps));

  return wasm.getDocumentInfo?.() ?? info;
}
