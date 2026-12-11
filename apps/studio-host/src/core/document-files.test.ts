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

  it('accepts spreadsheet and presentation files that the workspaces open', () => {
    for (const name of ['book.xlsx', 'BOOK.XLS', 'data.csv', 'data.tsv', 'deck.pptx', 'deck.PPT', 'old.doc']) {
      expect(isSupportedDocumentPath(name)).toBe(true);
    }
    expect(isSupportedDocumentPath('/tmp/archive.zip')).toBe(false);
    expect(findLatestSupportedDocumentPath(['/tmp/a.pdf', '/tmp/b.xlsx', '/tmp/c.png'])).toBe('/tmp/b.xlsx');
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

describe('SUPPORTED_FILE_ACCEPT', () => {
  it('matches the default #file-input accept in index.html and includes legacy .doc/.xls', async () => {
    const { SUPPORTED_FILE_ACCEPT } = await import('./document-files');
    const { default: html } = await import('../../index.html?raw');
    const accept = /id="file-input"[^>]*accept="([^"]+)"/.exec(html)?.[1];
    expect(accept).toBe(SUPPORTED_FILE_ACCEPT);
    expect(SUPPORTED_FILE_ACCEPT.split(',')).toEqual(expect.arrayContaining(['.doc', '.xls', '.ppt']));
  });
});
