const SUPPORTED_DOCUMENT_EXTENSIONS = ['.hwp', '.hwpx', '.docx'] as const;

export function isContentUri(value: string): boolean {
  return value.trim().toLowerCase().startsWith('content://');
}

export function isSupportedDocumentPath(value: string): boolean {
  if (isContentUri(value)) return true;
  const clean = value.trim().split(/[?#]/, 1)[0]?.toLowerCase() ?? '';
  return SUPPORTED_DOCUMENT_EXTENSIONS.some((extension) => clean.endsWith(extension));
}

export function hasSupportedDocumentPath(paths: string[]): boolean {
  return paths.some(isSupportedDocumentPath);
}

export function findLatestSupportedDocumentPath(paths: string[]): string | null {
  return [...paths].reverse().find(isSupportedDocumentPath) ?? null;
}
