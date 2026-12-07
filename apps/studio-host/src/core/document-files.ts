export function isContentUri(value: string): boolean {
  return value.trim().toLowerCase().startsWith('content://');
}

export function isSupportedDocumentPath(value: string): boolean {
  if (isContentUri(value)) return true;
  const clean = value.trim().split(/[?#]/, 1)[0]?.toLowerCase() ?? '';
  return clean.endsWith('.hwp') || clean.endsWith('.hwpx');
}

export function hasSupportedDocumentPath(paths: string[]): boolean {
  return paths.some(isSupportedDocumentPath);
}

export function findLatestSupportedDocumentPath(paths: string[]): string | null {
  return [...paths].reverse().find(isSupportedDocumentPath) ?? null;
}
