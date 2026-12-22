import { isZipBytes, readZipEntries } from '../../core/docx/zip';

/** OLE2 compound file holding a BIFF `Workbook`/`Book` stream (legacy `.xls`). */
export { isXlsOle2Bytes } from './xls-legacy-read';

export type SpreadsheetExt = 'xlsx' | 'xls' | 'csv' | 'tsv';

export function isSpreadsheetFileName(name: string): boolean {
  const clean = name.trim().split(/[?#]/, 1)[0]?.toLowerCase() ?? '';
  return clean.endsWith('.xlsx') || clean.endsWith('.xls') || clean.endsWith('.csv') || clean.endsWith('.tsv');
}

export function spreadsheetExtFromName(name: string): SpreadsheetExt {
  const clean = name.trim().split(/[?#]/, 1)[0]?.toLowerCase() ?? '';
  if (clean.endsWith('.csv')) return 'csv';
  if (clean.endsWith('.tsv')) return 'tsv';
  if (clean.endsWith('.xls')) return 'xls';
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
  if (ext === 'xls') return 'application/vnd.ms-excel';
  return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
}
