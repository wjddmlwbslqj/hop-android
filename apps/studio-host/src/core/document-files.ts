export function isContentUri(value: string): boolean {
  return value.trim().toLowerCase().startsWith('content://');
}

export function isSupportedDocumentPath(value: string): boolean {
  if (isContentUri(value)) return true;
  const lower = value.toLowerCase();
  return lower.endsWith('.hwp') || lower.endsWith('.hwpx');
}

export function hasSupportedDocumentPath(paths: string[]): boolean {
  return paths.some(isSupportedDocumentPath);
}

export function findLatestSupportedDocumentPath(paths: string[]): string | null {
  return [...paths].reverse().find(isSupportedDocumentPath) ?? null;
}
