import { DOCX_MIME, isDocxFileName } from './docx';
import { t } from '../hop-i18n';

/** Formats HOP writes natively. HWPX stays open-only (see docs/DEVELOPMENT.md). */
export type SaveFormat = 'hwp' | 'docx';

export interface SaveDialogFilter {
  name: string;
  extensions: string[];
}

const DOCUMENT_EXTENSION = /\.(hwp|hwpx|docx)$/i;

export function isDocumentFileName(name: string): boolean {
  return DOCUMENT_EXTENSION.test(name);
}

export function stripDocumentExtension(fileName: string): string {
  return fileName.replace(DOCUMENT_EXTENSION, '');
}

export function suggestedFileName(fileName: string, extension: SaveFormat | 'pdf'): string {
  return `${stripDocumentExtension(fileName) || 'document'}.${extension}`;
}

/** Picks the write format from the chosen name; unknown extensions keep the fallback. */
export function saveFormatForName(name: string, fallback: SaveFormat): SaveFormat {
  const clean = name.trim().split(/[?#]/, 1)[0] ?? '';
  if (isDocxFileName(clean)) return 'docx';
  if (/\.hwp$/i.test(clean)) return 'hwp';
  return fallback;
}

/**
 * Desktop dialogs list every writable format with the current one first.
 * Android's document creator takes MIME types instead of extensions, and only
 * DOCX needs one: HWP keeps the provider default as before.
 */
export function documentSaveFilters(preferred: SaveFormat, android: boolean): SaveDialogFilter[] {
  const docx: SaveDialogFilter = { name: t('hop.save.filterDocx'), extensions: ['docx'] };
  const hwp: SaveDialogFilter = { name: t('hop.save.filterHwp'), extensions: ['hwp'] };
  if (android) {
    return preferred === 'docx' ? [{ name: docx.name, extensions: [DOCX_MIME] }] : [];
  }
  return preferred === 'docx' ? [docx, hwp] : [hwp, docx];
}
