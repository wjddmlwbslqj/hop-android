import { describe, expect, it } from 'vitest';
import {
  classifyDriveFile,
  ensureFormatExtension,
  formatFileSize,
  formatModifiedDate,
  isSupportedDriveEntry,
  mimeForExtension,
  providerLabelKey,
  type DriveEntry,
} from './drive-types';

function makeEntry(overrides: Partial<DriveEntry> = {}): DriveEntry {
  return {
    id: 'id-1',
    name: 'sample.hwpx',
    path: '/sample.hwpx',
    isFolder: false,
    readOnly: false,
    ...overrides,
  };
}

describe('drive-types helpers', () => {
  it('classifies folders, Google exports, and HOP workspace files', () => {
    expect(classifyDriveFile(makeEntry({ name: 'Docs', isFolder: true }))).toBe('folder');
    expect(classifyDriveFile(makeEntry({ name: 'Proposal', exportExtension: 'docx' }))).toBe('document');
    expect(classifyDriveFile(makeEntry({ name: 'Budget', exportExtension: 'xlsx' }))).toBe('spreadsheet');
    expect(classifyDriveFile(makeEntry({ name: 'Deck', exportExtension: 'pptx' }))).toBe('presentation');

    expect(classifyDriveFile(makeEntry({ name: 'notice.hwp' }))).toBe('document');
    expect(classifyDriveFile(makeEntry({ name: 'notes.md' }))).toBe('document');
    expect(classifyDriveFile(makeEntry({ name: 'ledger.xlsx' }))).toBe('spreadsheet');
    expect(classifyDriveFile(makeEntry({ name: 'export.csv' }))).toBe('spreadsheet');
    expect(classifyDriveFile(makeEntry({ name: 'slides.pptx' }))).toBe('presentation');
    expect(classifyDriveFile(makeEntry({ name: 'photo.png' }))).toBe('unsupported');
  });

  it('determines whether drive entries are supported', () => {
    expect(isSupportedDriveEntry(makeEntry({ name: 'Folder', isFolder: true }))).toBe(true);
    expect(isSupportedDriveEntry(makeEntry({ name: 'report.docx' }))).toBe(true);
    expect(isSupportedDriveEntry(makeEntry({ name: 'archive.zip' }))).toBe(false);
  });

  it('formats file sizes across byte units', () => {
    expect(formatFileSize(null)).toBe('');
    expect(formatFileSize(-1)).toBe('');
    expect(formatFileSize(512)).toBe('512 B');
    expect(formatFileSize(2048)).toBe('2.0 KB');
    expect(formatFileSize(3 * 1024 * 1024)).toBe('3.0 MB');
  });

  it('formats modified dates safely', () => {
    expect(formatModifiedDate(null)).toBe('');
    expect(formatModifiedDate('not-a-date')).toBe('not-a-date');
    const formatted = formatModifiedDate('2026-12-15T01:02:03Z', 'en');
    expect(formatted).toContain('2026');
  });

  it('normalizes extensions and strips unsafe filename characters', () => {
    expect(ensureFormatExtension('report.hwp', 'hwpx')).toBe('report.hwpx');
    expect(ensureFormatExtension('bad/name:here?.docx', '.hwpx')).toBe('bad_name_here_.hwpx');
    expect(ensureFormatExtension('   ', 'pptx')).toBe('document.pptx');
  });

  it('resolves MIME types and provider label keys', () => {
    expect(mimeForExtension('.hwpx')).toBe('application/vnd.hancom.hwpx');
    expect(mimeForExtension('xlsx')).toContain('spreadsheetml');
    expect(mimeForExtension('bin')).toBe('application/octet-stream');

    expect(providerLabelKey('google-drive')).toBe('hop.drive.providerGoogle');
    expect(providerLabelKey('onedrive')).toBe('hop.drive.providerOneDrive');
    expect(providerLabelKey('webdav')).toBe('hop.drive.providerWebDav');
  });
});
