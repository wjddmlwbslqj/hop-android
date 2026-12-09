import { getLocale, t } from '../../hop-i18n';
import { runPrintJob } from '../../ui/print-job';
import { buildSheetPrintJob } from '../print/sheet-print-job';
import { selectionInfo, type SheetHostContext } from './sheet-host-context';
import type { SheetPrintScope } from './sheet-host-types';

const WORKBOOK_EXTENSION = /\.(xlsx|xlsm|xls|csv|tsv)$/i;

/** "Budget.xlsx" + "Q1" -> "Budget - Q1" (the print service and the PDF file name show it). */
export function printJobName(workbookTitle: string, sheetName: string): string {
  const base = workbookTitle.replace(WORKBOOK_EXTENSION, '').trim();
  return t('hop.sheetPrint.jobSheet', { name: base || sheetName, sheet: sheetName });
}

/**
 * Print / "Save as PDF" of the sheet or the selection. The grid is virtualized, so the page is
 * rebuilt from the workbook model inside the shared print container (`ui/print-job.ts`); the
 * live DOM is never printed. Resolves false when nothing was printed (empty, busy, failed).
 */
export function createPrintAction(ctx: SheetHostContext): (scope?: SheetPrintScope) => Promise<boolean> {
  let busy = false;
  return async (scope = 'sheet') => {
    if (busy) return false;
    const selection = selectionInfo(ctx);
    const sheetName = ctx.state.workbook.sheets[selection.sheetIndex]?.name ?? '';
    const job = buildSheetPrintJob({
      workbook: ctx.state.workbook,
      selection: { sheetIndex: selection.sheetIndex, range: selection.range },
      scope,
      title: sheetName,
    });
    if (!job) {
      ctx.toast(t('hop.sheetPrint.nothing'));
      return false;
    }
    // A printout never loses rows silently: say how many were left out of an oversized one (sh-06).
    if (job.omittedRows > 0) ctx.toast(t('hop.sheetLimits.printOmittedRows', { rows: job.omittedRows.toLocaleString(getLocale()) }));
    busy = true;
    try {
      ctx.options.onStatusMessage?.(t('hop.sheetPrint.preparing'));
      await runPrintJob({
        jobName: printJobName(ctx.state.workbook.title, job.sheetName),
        pageCss: job.pageCss,
        rootData: { kind: 'sheet', sheet: job.sheetName, range: job.rangeLabel, pageCount: String(job.pageCount) },
        buildContent(root) {
          // `job.html` is built from escaped text and whitelisted styles only (spreadsheet/print).
          root.innerHTML = job.html;
        },
        print: ctx.options.print,
        onStatus: ctx.options.onStatusMessage,
      });
      return true;
    } catch (error) {
      console.error('[sheet] print failed:', error);
      ctx.toast(t('hop.sheetPrint.failed'));
      return false;
    } finally {
      busy = false;
    }
  };
}
