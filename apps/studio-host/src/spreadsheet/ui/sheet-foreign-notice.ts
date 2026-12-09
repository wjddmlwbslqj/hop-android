import { showConfirm, showToast } from '@/upstream/ui';
import { t } from '../../hop-i18n';
import type { Workbook } from '../engine/workbook-model';
import { buildOpenNotice, buildSaveCopyPrompt, buildWriteReportNotice } from '../io/xlsx-notice';
import type { XlsxWriteReport } from '../io/xlsx-write-report';

/**
 * Notices around foreign `.xlsx` files (sh-12 / xlsx-02): ONE message when the file is opened listing what HOP
 * cannot keep, ONE question on the first save (save a copy instead of replacing the original), and ONE line after
 * a save that had to change something to fit the file format.
 */

const STICKY_TOAST_MS = 0;

export interface ForeignNotices {
  /** The user opened another file: forget the answer given for the previous one. */
  reset(): void;
  /** Open notice; does nothing when the file loses nothing. */
  afterOpen(wb: Workbook): void;
  /**
   * File name to save under, or null when the user declined. A file that loses content is saved as a copy
   * (`name (HOP copy).xlsx`); the question is asked once, later saves of the same file reuse the answer.
   */
  resolveSaveName(wb: Workbook, plainName: string): Promise<string | null>;
  /** Notice after a save; returns false when there was nothing to say. */
  afterWrite(report: XlsxWriteReport): boolean;
}

export function createForeignNotices(): ForeignNotices {
  let accepted: { source: string; copyName: string } | null = null;

  return {
    reset() {
      accepted = null;
    },
    afterOpen(wb) {
      const message = wb.source ? buildOpenNotice(wb.source.dropped, t) : null;
      if (message) showToast({ message, durationMs: STICKY_TOAST_MS, confirmLabel: t('hop.xlsxIo.openNoticeOk') });
    },
    async resolveSaveName(wb, plainName) {
      const source = wb.source;
      // Only a file that is still saved under the name it was opened with can be overwritten by mistake.
      if (!source || source.dropped.length === 0 || wb.title !== source.fileName) return plainName;
      if (accepted?.source === source.fileName) return accepted.copyName;
      const prompt = buildSaveCopyPrompt(plainName, source.dropped, t);
      if (!(await showConfirm(prompt.title, prompt.message))) return null;
      accepted = { source: source.fileName, copyName: prompt.copyName };
      return prompt.copyName;
    },
    afterWrite(report) {
      const message = buildWriteReportNotice(report, t);
      if (message) showToast({ message, durationMs: STICKY_TOAST_MS, confirmLabel: t('hop.xlsxIo.openNoticeOk') });
      return message !== null;
    },
  };
}
