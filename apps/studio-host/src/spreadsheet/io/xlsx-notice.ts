import type { DroppedKind } from './xlsx-features';
import { hasWriteIssues, type XlsxWriteReport } from './xlsx-write-report';

/**
 * Wording of the notices around foreign `.xlsx` files (pure: the translate function is injected, no DOM).
 *  - open:  ONE message listing everything HOP cannot keep when the file is saved again;
 *  - save:  the first save of such a file asks to save a COPY, so the original is never overwritten;
 *  - after: what was changed to fit the file format (cut-off text, formulas saved as text ...).
 */

/** `DroppedFeature` as stored on `Workbook.source` (the model does not know the io-layer kind names). */
export interface DroppedItem {
  kind: string;
  count: number;
}

export type Translate = (key: string, params?: Record<string, string | number>) => string;

const KIND_KEY: Record<DroppedKind, string> = {
  picture: 'hop.xlsxIo.kindPicture',
  shape: 'hop.xlsxIo.kindShape',
  chart: 'hop.xlsxIo.kindChart',
  chartSimplified: 'hop.xlsxIo.kindChartSimplified',
  pivotTable: 'hop.xlsxIo.kindPivotTable',
  table: 'hop.xlsxIo.kindTable',
  hyperlink: 'hop.xlsxIo.kindHyperlink',
  sparkline: 'hop.xlsxIo.kindSparkline',
  externalLink: 'hop.xlsxIo.kindExternalLink',
  conditionalFormat: 'hop.xlsxIo.kindConditionalFormat',
  dataValidation: 'hop.xlsxIo.kindDataValidation',
  protection: 'hop.xlsxIo.kindProtection',
  hiddenSheet: 'hop.xlsxIo.kindHiddenSheet',
};

/** `Pictures: 2; Pivot tables: 1` (the separator is part of the catalog: `, ` in Korean, `; ` in English). */
export function describeDropped(dropped: readonly DroppedItem[], t: Translate): string {
  return dropped
    .filter((item) => item.kind in KIND_KEY)
    .map((item) => t(KIND_KEY[item.kind as DroppedKind], { n: item.count }))
    .join(t('hop.xlsxIo.listSeparator'));
}

export function buildOpenNotice(dropped: readonly DroppedItem[], t: Translate): string | null {
  if (dropped.length === 0) return null;
  return t('hop.xlsxIo.openNotice', { list: describeDropped(dropped, t) });
}

/** `report.xlsx` -> `report (HOP copy).xlsx`; a name that already is a copy stays as it is. */
export function copyFileName(fileName: string, t: Translate): string {
  const suffix = t('hop.xlsxIo.copySuffix');
  const match = /^(.*?)(\.xlsx)?$/i.exec(fileName);
  const base = match?.[1] || fileName;
  const ext = match?.[2] ?? '.xlsx';
  return base.endsWith(suffix) ? `${base}${ext}` : `${base}${suffix}${ext}`;
}

export interface SaveCopyPrompt {
  title: string;
  message: string;
  copyName: string;
}

export function buildSaveCopyPrompt(fileName: string, dropped: readonly DroppedItem[], t: Translate): SaveCopyPrompt {
  const copyName = copyFileName(fileName, t);
  return {
    title: t('hop.xlsxIo.saveCopyTitle'),
    message: t('hop.xlsxIo.saveCopyMessage', { list: describeDropped(dropped, t), name: copyName }),
    copyName,
  };
}

/** What the writer changed to fit the file format (null when nothing). */
export function buildWriteReportNotice(report: XlsxWriteReport, t: Translate): string | null {
  if (!hasWriteIssues(report)) return null;
  const lines = [t('hop.xlsxIo.writeHeader')];
  if (report.truncatedTexts > 0) lines.push(t('hop.xlsxIo.writeTruncated', { n: report.truncatedTexts }));
  if (report.invalidFormulas > 0) lines.push(t('hop.xlsxIo.writeInvalidFormula', { n: report.invalidFormulas }));
  if (report.valueOnlyFormulas > 0) lines.push(t('hop.xlsxIo.writeValueOnly', { n: report.valueOnlyFormulas }));
  if (report.circularReferences > 0) lines.push(t('hop.xlsxIo.writeCircular', { n: report.circularReferences }));
  return lines.join('\n');
}
