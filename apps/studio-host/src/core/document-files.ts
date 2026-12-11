export type DocumentFormat = 'hwp' | 'hwpx' | 'docx';

/** Every extension the shared #file-input accepts, in all workspaces (index.html carries the same list). */
export const SUPPORTED_FILE_ACCEPT = '.hwp,.hwpx,.docx,.doc,.md,.txt,.xlsx,.xls,.csv,.tsv,.pptx,.ppt';

export function isContentUri(value: string): boolean {
  return value.trim().toLowerCase().startsWith('content://');
}

export function detectDocumentFormatFromName(value: string): DocumentFormat {
  const clean = value.trim().split(/[?#]/, 1)[0]?.toLowerCase() ?? '';
  if (clean.endsWith('.docx') || clean.endsWith('.doc')) return 'docx';
  if (clean.endsWith('.hwpx')) return 'hwpx';
  return 'hwp';
}

const OPENABLE_FILE_EXTENSIONS = [
  '.hwp', '.hwpx', '.docx', '.doc',
  '.xlsx', '.xls', '.csv', '.tsv',
  '.pptx', '.ppt',
] as const;

export function isSupportedDocumentPath(value: string): boolean {
  if (isContentUri(value)) return true;
  const clean = value.trim().split(/[?#]/, 1)[0]?.toLowerCase() ?? '';
  return OPENABLE_FILE_EXTENSIONS.some((extension) => clean.endsWith(extension));
}

/** Word 97-2003 binary name; such a file is edited through the DOCX pipeline and must not be saved back as ZIP. */
export function isLegacyWordDocName(value: string): boolean {
  return (value.trim().split(/[?#]/, 1)[0]?.toLowerCase() ?? '').endsWith('.doc');
}

export function hasSupportedDocumentPath(paths: string[]): boolean {
  return paths.some(isSupportedDocumentPath);
}

export function findLatestSupportedDocumentPath(paths: string[]): string | null {
  return [...paths].reverse().find(isSupportedDocumentPath) ?? null;
}
