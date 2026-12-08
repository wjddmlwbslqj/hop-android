import { isZipBytes, readZipEntries } from '../../core/docx/zip';
import { hasPowerPointDocumentStream } from './ppt-legacy-read';

export type PresentationExt = 'pptx' | 'ppt';

const OLE2_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

export function isPresentationFileName(name: string): boolean {
  const clean = name.trim().split(/[?#]/, 1)[0]?.toLowerCase() ?? '';
  return clean.endsWith('.pptx') || clean.endsWith('.ppt');
}

export function presentationExtFromName(name: string): PresentationExt {
  const clean = name.trim().split(/[?#]/, 1)[0]?.toLowerCase() ?? '';
  return clean.endsWith('.ppt') ? 'ppt' : 'pptx';
}

export async function isPptxZipBytes(bytes: Uint8Array): Promise<boolean> {
  if (!isZipBytes(bytes)) return false;
  try {
    const entries = await readZipEntries(bytes);
    return entries.has('ppt/presentation.xml');
  } catch {
    return false;
  }
}

export function isLegacyPptOleBytes(bytes: Uint8Array): boolean {
  if (bytes.byteLength < 512) return false;
  for (let i = 0; i < OLE2_SIGNATURE.length; i += 1) {
    if (bytes[i] !== OLE2_SIGNATURE[i]) return false;
  }
  return hasPowerPointDocumentStream(bytes);
}

export function presentationMimeType(ext: PresentationExt): string {
  return ext === 'ppt'
    ? 'application/vnd.ms-powerpoint'
    : 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
}
