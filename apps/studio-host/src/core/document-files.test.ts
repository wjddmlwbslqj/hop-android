import { describe, expect, it } from 'vitest';
import {
  findLatestSupportedDocumentPath,
  hasSupportedDocumentPath,
  isContentUri,
  isSupportedDocumentPath,
} from './document-files';

describe('document-files', () => {
  it('matches supported document paths and Android content URIs', () => {
    expect(isSupportedDocumentPath('report.hwp')).toBe(true);
    expect(isSupportedDocumentPath('report.HWPX')).toBe(true);
    expect(isSupportedDocumentPath('report.docx')).toBe(true);
    expect(isSupportedDocumentPath('C:\\Docs\\Report.DOCX')).toBe(true);
    expect(isSupportedDocumentPath('report.doc')).toBe(false);
    expect(isSupportedDocumentPath('content://com.android.providers.downloads/document/42')).toBe(true);
    expect(isContentUri('content://com.android.providers.downloads/document/42')).toBe(true);
    expect(isContentUri('/tmp/report.hwp')).toBe(false);
    expect(isSupportedDocumentPath('report.pdf')).toBe(false);
  });

  it('detects whether a path list contains a supported document', () => {
    expect(hasSupportedDocumentPath(['notes.txt', 'report.hwpx'])).toBe(true);
    expect(hasSupportedDocumentPath(['notes.txt', 'content://docs/1'])).toBe(true);
    expect(hasSupportedDocumentPath(['notes.txt', 'report.pdf'])).toBe(false);
    expect(hasSupportedDocumentPath(['notes.txt', 'memo.docx'])).toBe(true);
  });

  it('returns the most recent supported document path', () => {
    expect(
      findLatestSupportedDocumentPath(['older.hwp', 'notes.txt', 'newer.hwpx']),
    ).toBe('newer.hwpx');
    expect(
      findLatestSupportedDocumentPath(['older.hwp', 'content://docs/latest']),
    ).toBe('content://docs/latest');
    expect(findLatestSupportedDocumentPath(['notes.txt', 'report.pdf'])).toBeNull();
  });
});
