import { describe, expect, it } from 'vitest';
import {
  detectDocumentFormatFromName,
  findLatestSupportedDocumentPath,
  hasSupportedDocumentPath,
  isContentUri,
  isSupportedDocumentPath,
} from './document-files';

describe('document-files', () => {
  it('matches supported document paths and Android content URIs', () => {
    expect(isSupportedDocumentPath('report.hwp')).toBe(true);
    expect(isSupportedDocumentPath('report.HWPX')).toBe(true);
    expect(isSupportedDocumentPath('report.DOCX')).toBe(true);
    expect(isSupportedDocumentPath('content://com.android.providers.downloads/document/42')).toBe(true);
    expect(isContentUri('content://com.android.providers.downloads/document/42')).toBe(true);
    expect(isContentUri('/tmp/report.hwp')).toBe(false);
    expect(isSupportedDocumentPath('report.pdf')).toBe(false);
    expect(detectDocumentFormatFromName('draft.DOCX?v=1')).toBe('docx');
    expect(detectDocumentFormatFromName('draft.hwpx')).toBe('hwpx');
    expect(detectDocumentFormatFromName('draft.hwp')).toBe('hwp');
  });

  it('detects whether a path list contains a supported document', () => {
    expect(hasSupportedDocumentPath(['notes.txt', 'report.hwpx'])).toBe(true);
    expect(hasSupportedDocumentPath(['notes.txt', 'report.docx'])).toBe(true);
    expect(hasSupportedDocumentPath(['notes.txt', 'content://docs/1'])).toBe(true);
    expect(hasSupportedDocumentPath(['notes.txt', 'report.pdf'])).toBe(false);
  });

  it('returns the most recent supported document path', () => {
    expect(
      findLatestSupportedDocumentPath(['older.hwp', 'notes.txt', 'newer.hwpx']),
    ).toBe('newer.hwpx');
    expect(
      findLatestSupportedDocumentPath(['older.hwp', 'notes.txt', 'latest.docx']),
    ).toBe('latest.docx');
    expect(
      findLatestSupportedDocumentPath(['older.hwp', 'content://docs/latest']),
    ).toBe('content://docs/latest');
    expect(findLatestSupportedDocumentPath(['notes.txt', 'report.pdf'])).toBeNull();
  });
});
