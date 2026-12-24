import { isSupportedDocumentPath } from '../core/document-files';
import { isMarkdownOrTextFileName } from '../core/formats/markdown';
import { isPresentationFileName } from '../presentation/io/presentation-files';
import { isSpreadsheetFileName } from '../spreadsheet/io/spreadsheet-files';

export type DriveProviderKind = 'google-drive' | 'onedrive' | 'webdav';

export type DriveWorkspaceMode = 'document' | 'spreadsheet' | 'presentation';

export type DriveEntryKind = 'folder' | DriveWorkspaceMode | 'unsupported';

export interface DriveMountSummary {
  id: string;
  kind: DriveProviderKind;
  name: string;
  accountLabel?: string | null;
  baseUrl?: string | null;
  rootFolderId?: string | null;
  connected: boolean;
  hasRefreshToken: boolean;
  createdAt: string;
  lastUsedAt?: string | null;
}

export interface DriveEntry {
  id: string;
  name: string;
  path: string;
  isFolder: boolean;
  size?: number | null;
  modifiedTime?: string | null;
  mimeType?: string | null;
  etag?: string | null;
  parentId?: string | null;
  readOnly: boolean;
  exportExtension?: string | null;
}

export interface DriveListResult {
  mountId: string;
  folderId: string;
  folderName: string;
  entries: DriveEntry[];
}

export interface DriveReadResult {
  entry: DriveEntry;
  fileName: string;
  mimeType: string;
  exportedFromGoogle: boolean;
  contentBase64: string;
}

export interface DriveWriteResult {
  entry: DriveEntry;
}

export interface DriveTestResult {
  ok: boolean;
  accountLabel?: string | null;
  message: string;
}

export interface DriveCreateMountInput {
  kind: DriveProviderKind;
  name: string;
  baseUrl?: string;
  rootFolderId?: string;
  username?: string;
  password?: string;
  accessToken?: string;
  refreshToken?: string;
  clientId?: string;
  clientSecret?: string;
}

export interface DriveOAuthStartRequest {
  kind: DriveProviderKind;
  name: string;
  clientId?: string;
  clientSecret?: string;
  rootFolderId?: string;
  useCustomScheme: boolean;
}

export interface DriveOAuthStartResponse {
  sessionId: string;
  authUrl: string;
  redirectUri: string;
}

export type DriveOAuthPollResponse =
  | { status: 'pending' }
  | { status: 'codeReceived'; callbackUrl: string }
  | { status: 'completed'; mount: DriveMountSummary }
  | { status: 'failed'; message: string }
  | { status: 'cancelled' };

export interface RemoteFileBinding {
  workspace: DriveWorkspaceMode;
  mountId: string;
  mountName: string;
  providerKind: DriveProviderKind;
  itemId: string;
  parentId: string;
  fileName: string;
  mimeType: string;
  etag?: string | null;
  exportedFromGoogle: boolean;
}

const MIME_BY_EXT: Record<string, string> = {
  hwp: 'application/x-hwp',
  hwpx: 'application/vnd.hancom.hwpx',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  csv: 'text/csv;charset=utf-8',
  tsv: 'text/tab-separated-values;charset=utf-8',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  ppt: 'application/vnd.ms-powerpoint',
};

export function classifyDriveFile(entry: Pick<DriveEntry, 'name' | 'isFolder' | 'mimeType' | 'exportExtension'>): DriveEntryKind {
  if (entry.isFolder) return 'folder';
  const ext = entry.exportExtension?.toLowerCase();
  if (ext === 'docx') return 'document';
  if (ext === 'xlsx') return 'spreadsheet';
  if (ext === 'pptx') return 'presentation';
  const name = entry.name.trim();
  if (isSpreadsheetFileName(name)) return 'spreadsheet';
  if (isPresentationFileName(name)) return 'presentation';
  if (isSupportedDocumentPath(name) || isMarkdownOrTextFileName(name)) return 'document';
  return 'unsupported';
}

export function isSupportedDriveEntry(entry: Pick<DriveEntry, 'name' | 'isFolder' | 'mimeType' | 'exportExtension'>): boolean {
  return classifyDriveFile(entry) !== 'unsupported';
}

export function formatFileSize(bytes?: number | null): string {
  if (typeof bytes !== 'number' || !Number.isFinite(bytes) || bytes < 0) return '';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

export function formatModifiedDate(iso?: string | null, locale: string = 'ko'): string {
  if (!iso) return '';
  const ts = Date.parse(iso);
  if (!Number.isFinite(ts)) return iso;
  try {
    return new Date(ts).toLocaleDateString(locale === 'en' ? 'en-US' : 'ko-KR', {
      year: 'numeric',
      month: 'short',
      day: 'numeric',
    });
  } catch {
    return iso.slice(0, 10);
  }
}

export function ensureFormatExtension(fileName: string, ext: string): string {
  const cleanExt = ext.replace(/^\./, '').toLowerCase();
  const base = fileName.trim().replace(/[\\/:*?"<>|]+/g, '_') || 'document';
  const stripped = base.replace(/\.(hwp|hwpx|docx|doc|xlsx|xls|csv|tsv|pptx|ppt|md|txt)$/i, '') || 'document';
  return `${stripped}.${cleanExt}`;
}

export function mimeForExtension(ext: string): string {
  const cleanExt = ext.replace(/^\./, '').toLowerCase();
  return MIME_BY_EXT[cleanExt] ?? 'application/octet-stream';
}

export function providerLabelKey(kind: DriveProviderKind):
  | 'hop.drive.providerGoogle'
  | 'hop.drive.providerOneDrive'
  | 'hop.drive.providerWebDav' {
  if (kind === 'google-drive') return 'hop.drive.providerGoogle';
  if (kind === 'onedrive') return 'hop.drive.providerOneDrive';
  return 'hop.drive.providerWebDav';
}
