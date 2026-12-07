import { isZipBytes, readZipEntries } from '../../core/docx/zip';

export type SpreadsheetExt = 'xlsx' | 'csv' | 'tsv';

export function isSpreadsheetFileName(name: string): boolean {
  const clean = name.trim().split(/[?#]/, 1)[0]?.toLowerCase() ?? '';
  return clean.endsWith('.xlsx') || clean.endsWith('.csv') || clean.endsWith('.tsv');
}

export function spreadsheetExtFromName(name: string): SpreadsheetExt {
  const clean = name.trim().split(/[?#]/, 1)[0]?.toLowerCase() ?? '';
  if (clean.endsWith('.csv')) return 'csv';
  if (clean.endsWith('.tsv')) return 'tsv';
  return 'xlsx';
}

export async function isXlsxZipBytes(bytes: Uint8Array): Promise<boolean> {
  if (!isZipBytes(bytes)) return false;
  try {
    const entries = await readZipEntries(bytes);
    return entries.has('xl/workbook.xml');
  } catch {
    return false;
  }
}

export function spreadsheetMimeType(ext: SpreadsheetExt): string {
  if (ext === 'csv') return 'text/csv;charset=utf-8';
  if (ext === 'tsv') return 'text/tab-separated-values;charset=utf-8';
  return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
}
