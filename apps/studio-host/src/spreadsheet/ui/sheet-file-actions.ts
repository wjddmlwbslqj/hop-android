import { openOrShareFileOnAndroid } from '../../core/android-bridge';
import { isZipBytes } from '../../core/docx/zip';
import { detectDesktopPlatform } from '../../core/platform';
import { t } from '../../hop-i18n';
import { exportSheetToDelimited, parseDelimitedToWorkbook } from '../io/csv-codec';
import { isXlsOle2Bytes } from '../io/spreadsheet-files';
import { readXlsx } from '../io/xlsx-read';
import { writeXlsx } from '../io/xlsx-write';
import type { Workbook } from '../engine/workbook-model';
import { createForeignNotices } from './sheet-foreign-notice';
import { decodeCsvAs, decodeCsvBytes, encodeCsvText, type CsvEncoding } from './csv-decode';
import type { SheetHostContext } from './sheet-host-context';
import {
  XLS_MIME,
  convertedFileName,
  exportWorkbookAsXls,
  openXlsWorkbook,
  sheetConversionTarget,
  showConversionNotices,
} from './sheet-format-convert';

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const CSV_MIME = 'text/csv;charset=utf-8';

function downloadBlob(bytes: Uint8Array, fileName: string, mime: string): void {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const url = URL.createObjectURL(new Blob([copy], { type: mime }));
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.click();
  window.setTimeout(() => URL.revokeObjectURL(url), 4000);
}

export interface FileActions {
  exportXlsx(): Promise<void>;
  /** `bom: true` writes UTF-8 with a byte order mark (older spreadsheet apps need it for Hangul). */
  exportCsv(opts?: { bom?: boolean }): void;
  exportXlsxBytes(): Promise<Uint8Array>;
  /** Save as the counterpart format: `.xls` from `.xlsx`/new workbooks, `.xlsx` from `.xls`; lossy content is listed. */
  convertFormat(): Promise<void>;
  /** Extension `convertFormat` saves to, for the menu label. */
  conversionTarget(): 'xls' | 'xlsx';
  /** Parse `.csv` / `.tsv` / `.xlsx` / `.xls` bytes into a workbook (does not touch the host). */
  readWorkbook(bytes: Uint8Array, fileName: string): Promise<Workbook>;
}

export function createFileActions(ctx: SheetHostContext): FileActions {
  const notices = createForeignNotices();
  const deliver = (bytes: Uint8Array, name: string, mime: string, announce = true): void => {
    if (!(detectDesktopPlatform() === 'android' && openOrShareFileOnAndroid(bytes, name, mime, 'share'))) {
      downloadBlob(bytes, name, mime);
    }
    if (announce) ctx.toast(t('hop.status.saved'));
  };

  return {
    async exportXlsx() {
      const wb = ctx.state.workbook;
      // A workbook opened from book.csv saves as book.xlsx, not book.csv.xlsx.
      const fileName = await notices.resolveSaveName(wb, `${wb.title.replace(/\.(xlsx|xls|csv|tsv)$/i, '') || 'sheet'}.xlsx`);
      if (fileName === null) return;
      // Edits made while the file is written belong to no saved file: only the snapshotted version is clean.
      const snapshotVersion = ctx.state.version;
      const { bytes, report } = await writeXlsx(wb);
      if (await ctx.options.onSaveBytes?.(bytes, fileName, 'xlsx')) {
        if (ctx.state.workbook === wb) ctx.markSaved(snapshotVersion);
        return;
      }
      // The notice about changes made to fit the file format replaces the plain "saved" toast.
      deliver(bytes, fileName, XLSX_MIME, !notices.afterWrite(report));
      // Only the workbook format keeps formatting and charts; a CSV copy does not make the document "saved".
      // A workbook opened while this one was written is not the saved one.
      if (ctx.state.workbook === wb) ctx.markSaved(snapshotVersion);
    },
    exportCsv(opts) {
      const bytes = encodeCsvText(exportSheetToDelimited(ctx.sheet(), ','), opts?.bom === true);
      const base = ctx.state.workbook.title.replace(/\.(xlsx|xls|csv|tsv)$/i, '') || 'sheet';
      deliver(bytes, `${base}.csv`, CSV_MIME);
    },
    exportXlsxBytes: async () => (await writeXlsx(ctx.state.workbook)).bytes,
    conversionTarget: () => sheetConversionTarget(ctx.state.workbook.title),
    async convertFormat() {
      const wb = ctx.state.workbook;
      if (sheetConversionTarget(wb.title) === 'xlsx') {
        const { bytes, report } = await writeXlsx(wb);
        deliver(bytes, convertedFileName(wb.title, 'xlsx'), XLSX_MIME, !notices.afterWrite(report));
        return;
      }
      const result = exportWorkbookAsXls(wb);
      deliver(result.bytes, result.fileName, XLS_MIME, result.notices.length === 0);
      showConversionNotices('hop.xlsLegacy.convertNotice', result.notices, { name: result.fileName });
    },
    async readWorkbook(bytes, fileName) {
      notices.reset();
      const lower = fileName.toLowerCase();
      if (lower.endsWith('.csv') || lower.endsWith('.tsv')) return readDelimited(ctx, bytes, fileName);
      if (isXlsOle2Bytes(bytes) || (lower.endsWith('.xls') && !isZipBytes(bytes))) return openXlsWorkbook(bytes, fileName);
      const { workbook } = await readXlsx(bytes, fileName);
      notices.afterOpen(workbook);
      return workbook;
    },
  };
}

/** Reopens the same bytes with the encoding the user picked (replaces the workbook just opened). */
function reopenAs(ctx: SheetHostContext, opened: Workbook, bytes: Uint8Array, fileName: string, encoding: CsvEncoding): void {
  // Only the untouched workbook from this file is replaced; never another file or the user's edits.
  if (ctx.state.workbook !== opened || ctx.isDirty()) return;
  ctx.loadWorkbook(parseDelimitedToWorkbook(decodeCsvAs(bytes, encoding), fileName));
  ctx.sync(true);
}

/** Decodes a CSV/TSV (UTF-8 or legacy Korean CP949) and tells the user when it was not plain UTF-8. */
function readDelimited(ctx: SheetHostContext, bytes: Uint8Array, fileName: string): Workbook {
  const decoded = decodeCsvBytes(bytes);
  const workbook = parseDelimitedToWorkbook(decoded.text, fileName);
  if (decoded.encoding === 'cp949') {
    ctx.toast(t('hop.sheetGridInput.csvLegacyKorean'), {
      label: t('hop.sheetGridInput.csvReopenAsUtf8'),
      onClick: () => reopenAs(ctx, workbook, bytes, fileName, 'utf-8'),
    });
  } else if (decoded.ambiguous) {
    ctx.toast(t('hop.sheetGridInput.csvUnknownEncoding'), {
      label: t('hop.sheetGridInput.csvReopenAsKorean'),
      onClick: () => reopenAs(ctx, workbook, bytes, fileName, 'cp949'),
    });
  }
  return workbook;
}
