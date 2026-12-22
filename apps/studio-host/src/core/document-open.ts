import type { DocumentInfo, WasmBridge } from '@/upstream/core';
import { showHwpPasswordDialog } from '@/upstream/ui';
import {
  hydrateDocxDocumentIntoWasm,
  isDocxBytes,
  loadDocxIntoWasm,
  type DocxWasmTarget,
} from './docx';
import { isDocBytes, readDocAsDocxDocument } from './doc';
import type { ConversionNotice } from './format-conversion';
import { isMarkdownOrTextFileName, parseMarkdownToDocxDoc } from './formats/markdown';
import { t } from '../hop-i18n';
import {
  isDrmError,
  isPasswordMismatchError,
  isPasswordRequiredError,
  isUnsupportedEncryptionError,
} from './encrypted-document-errors';

type DocumentLoader = Pick<WasmBridge, 'loadDocument' | 'loadDocumentWithPassword' | 'getDocumentInfo'> &
  Partial<Pick<WasmBridge, 'createNewDocument'>> & {
    fileName?: string;
  };

// Upstream's open orchestration is private to its main.ts. Keep this adapter
// limited to DOC/DOCX/Markdown/TXT detection + password prompting; filesystem and session ownership stay native.
// `onConversionNotices` receives what a .doc import could not carry over, so the caller can show it.
export async function loadDocumentForOpen(
  wasm: DocumentLoader, bytes: Uint8Array, fileName: string,
  onConversionNotices?: (notices: ConversionNotice[]) => void,
): Promise<DocumentInfo | null> {
  if (isDocBytes(bytes)) {
    if (typeof wasm.createNewDocument !== 'function') {
      throw new Error(t('hop.status.engineInitFailed', { error: 'missing createNewDocument' }));
    }
    const { document, notices } = readDocAsDocxDocument(bytes);
    const info = hydrateDocxDocumentIntoWasm(wasm as unknown as DocxWasmTarget, document, fileName);
    onConversionNotices?.(notices);
    return info;
  }

  if (await isDocxBytes(bytes)) {
    if (typeof wasm.createNewDocument !== 'function') {
      throw new Error(t('hop.status.engineInitFailed', { error: 'missing createNewDocument' }));
    }
    return loadDocxIntoWasm(wasm as unknown as DocxWasmTarget, bytes, fileName);
  }

  if (isMarkdownOrTextFileName(fileName)) {
    if (typeof wasm.createNewDocument !== 'function') {
      throw new Error(t('hop.status.engineInitFailed', { error: 'missing createNewDocument' }));
    }
    const text = new TextDecoder('utf-8').decode(bytes);
    const parsed = parseMarkdownToDocxDoc(text, /\.txt$/i.test(fileName.trim()));
    return hydrateDocxDocumentIntoWasm(wasm as unknown as DocxWasmTarget, parsed, fileName);
  }

  try {
    return wasm.loadDocument(bytes, fileName);
  } catch (error) {
    if (!isPasswordRequiredError(error)) throw error;
  }

  let retryMessage: string | undefined;
  while (true) {
    const password = await showHwpPasswordDialog(fileName, retryMessage);
    if (password === null) return null;
    try {
      wasm.loadDocumentWithPassword(bytes, password, fileName);
      return wasm.getDocumentInfo();
    } catch (error) {
      if (isPasswordMismatchError(error)) {
        retryMessage = t('hop.document.passwordMismatch');
        continue;
      }
      if (isUnsupportedEncryptionError(error)) {
        throw new Error(t('hop.document.unsupportedEncryption'));
      }
      if (isDrmError(error)) throw new Error(t('hop.document.drmUnsupported'));
      throw new Error(t('hop.document.encryptedOpenFailed'));
    }
  }
}
