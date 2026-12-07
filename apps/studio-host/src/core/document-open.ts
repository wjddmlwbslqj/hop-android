import type { DocumentInfo, WasmBridge } from '@/upstream/core';
import { showHwpPasswordDialog } from '@/upstream/ui';
import { t } from '../hop-i18n';
import { convertDocxToHwpx, isDocxBytes, isDocxFileName } from './docx';

type DocumentLoader = Pick<WasmBridge, 'loadDocument' | 'loadDocumentWithPassword' | 'getDocumentInfo'>;

export interface OpenedDocumentInfo extends DocumentInfo {
  /** Content-free converter warning codes, present only for DOCX sources. */
  conversionWarnings?: readonly string[];
}

const COMPOUND_FILE_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const ZIP_SIGNATURE = [0x50, 0x4b, 0x03, 0x04];

/**
 * DOCX bytes always go through the converter. A `.docx` name alone also does,
 * unless the bytes are already an engine container: a dirty DOCX tab keeps its
 * title but snapshots engine HWP bytes, which must load unchanged.
 */
export function isDocxSource(bytes: Uint8Array, fileName: string): boolean {
  if (isDocxBytes(bytes)) return true;
  return isDocxFileName(fileName) && !hasEngineContainerSignature(bytes);
}

// Upstream's open orchestration is private to its main.ts. Keep this adapter
// limited to format conversion and password prompting; filesystem and session
// ownership stay native.
export async function loadDocumentForOpen(
  wasm: DocumentLoader, bytes: Uint8Array, fileName: string,
): Promise<OpenedDocumentInfo | null> {
  if (isDocxSource(bytes, fileName)) return loadDocxDocument(wasm, bytes, fileName);

  try {
    return wasm.loadDocument(bytes, fileName);
  } catch (error) {
    if (!String(error).includes('비밀번호가 필요한 암호 문서')) throw error;
  }

  let retryMessage: string | undefined;
  while (true) {
    const password = await showHwpPasswordDialog(fileName, retryMessage);
    if (password === null) return null;
    try {
      wasm.loadDocumentWithPassword(bytes, password, fileName);
      return wasm.getDocumentInfo();
    } catch (error) {
      const message = String(error);
      if (message.includes('비밀번호가 일치하지 않거나 암호화 데이터가 손상되었습니다')) {
        retryMessage = t('hop.document.passwordMismatch');
        continue;
      }
      if (message.includes('지원하지 않는 암호화 방식')) {
        throw new Error(t('hop.document.unsupportedEncryption'));
      }
      if (message.includes('DRM')) throw new Error(t('hop.document.drmUnsupported'));
      throw new Error(t('hop.document.encryptedOpenFailed'));
    }
  }
}

/** Appends a content-free DOCX conversion notice to a status message. */
export function withConversionNotice(message: string, info: OpenedDocumentInfo | null | undefined): string {
  const warnings = info?.conversionWarnings ?? [];
  if (warnings.length === 0) return message;
  return `${message} · ${t('hop.docx.openWarnings', { count: warnings.length, codes: warnings.join(', ') })}`;
}

function loadDocxDocument(wasm: DocumentLoader, bytes: Uint8Array, fileName: string): OpenedDocumentInfo {
  let converted: ReturnType<typeof convertDocxToHwpx>;
  try {
    converted = convertDocxToHwpx(bytes);
  } catch (error) {
    const reason = error instanceof Error ? error.message : String(error);
    throw new Error(t('hop.docx.convertFailed', { error: reason }));
  }
  // The engine keeps the DOCX name so titles, tabs and Save stay in DOCX terms.
  const info = wasm.loadDocument(converted.bytes, fileName);
  if (converted.warnings.length === 0) return info;
  return { ...info, conversionWarnings: [...converted.warnings] };
}

function hasEngineContainerSignature(bytes: Uint8Array): boolean {
  return startsWith(bytes, COMPOUND_FILE_SIGNATURE) || startsWith(bytes, ZIP_SIGNATURE);
}

function startsWith(bytes: Uint8Array, signature: readonly number[]): boolean {
  return bytes.length >= signature.length && signature.every((value, index) => bytes[index] === value);
}
