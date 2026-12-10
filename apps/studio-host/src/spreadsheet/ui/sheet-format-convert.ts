import { showToast } from '@/upstream/ui';
import { formatOfFileName, renameToFormat, type ConversionNotice } from '../../core/format-conversion';
import { t } from '../../hop-i18n';
import type { Workbook } from '../engine/workbook-model';
import { XlsReadError, readXls } from '../io/xls-legacy-read';
import { writeXls } from '../io/xls-legacy-write';

const READ_ERROR_KEYS: Record<XlsReadError['reason'], string> = {
  notXls: 'hop.xlsLegacy.notXls',
  encrypted: 'hop.xlsLegacy.encrypted',
  unsupportedVersion: 'hop.xlsLegacy.unsupportedVersion',
};

export const XLS_MIME = 'application/vnd.ms-excel';

/** `.xls` for a workbook opened from `.xlsx`, `.csv`, `.tsv` or a new one; `.xlsx` for one opened from `.xls`. */
export function sheetConversionTarget(title: string): 'xls' | 'xlsx' {
  return formatOfFileName(title) === 'xls' ? 'xlsx' : 'xls';
}

export function convertedFileName(title: string, target: 'xls' | 'xlsx'): string {
  return renameToFormat(title.replace(/\.(csv|tsv)$/i, '') || 'sheet', target);
}

/** One sticky toast listing every notice; does nothing when there is none. */
export function showConversionNotices(headerKey: string, notices: ConversionNotice[], params: Record<string, string> = {}): void {
  if (notices.length === 0) return;
  const list = notices.map((n) => `- ${t(n.key, n.params)}`).join('\n');
  showToast({ message: t(headerKey, { ...params, list }), durationMs: 0, confirmLabel: t('hop.xlsLegacy.noticeOk') });
}

/** Saves the workbook as `.xls`; the notices list what the BIFF8 file does not carry. */
export function exportWorkbookAsXls(wb: Workbook): { bytes: Uint8Array; fileName: string; notices: ConversionNotice[] } {
  const { bytes, notices } = writeXls(wb);
  return { bytes, fileName: convertedFileName(wb.title, 'xls'), notices };
}

/** Opens a `.xls`; read errors come back as translated messages, lost content as an open notice. */
export function openXlsWorkbook(bytes: Uint8Array, fileName: string): Workbook {
  try {
    const { workbook, notices } = readXls(bytes, fileName);
    showConversionNotices('hop.xlsLegacy.openNotice', notices);
    return workbook;
  } catch (error) {
    if (error instanceof XlsReadError) throw new Error(t(READ_ERROR_KEYS[error.reason]));
    throw error;
  }
}
