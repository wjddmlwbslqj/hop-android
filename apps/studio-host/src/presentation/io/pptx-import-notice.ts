/**
 * The ONE notice shown after a PPTX was opened when part of it could not be kept as it was (pure).
 *
 * Every category of the import report becomes one clause of a single message, so a deck with a radar chart, a flow-chart
 * shape and a SmartArt gives the user one toast instead of three, and a clean import gives none.
 */
import { t } from '../../hop-i18n';
import { pluralKey } from '../../hop-i18n/plural';
import { hasImportWarnings, type PptxImportReport } from './pptx-read-context';

type Translate = (key: string, params?: Record<string, string | number>) => string;

const CLAUSES: ReadonlyArray<readonly [keyof PptxImportReport, string]> = [
  ['approximatedCharts', 'hop.pptxIo.clauseCharts'],
  ['approximatedShapes', 'hop.pptxIo.clauseShapes'],
  ['mergedTables', 'hop.pptxIo.clauseTables'],
  ['unrenderableImages', 'hop.pptxIo.clauseImages'],
  ['skippedObjects', 'hop.pptxIo.clauseSkipped'],
];

/** The notice text, or null when nothing was approximated or left out. */
export function buildImportNotice(report: PptxImportReport, translate: Translate = t): string | null {
  if (!hasImportWarnings(report)) return null;
  const clauses = CLAUSES.filter(([field]) => report[field] > 0).map(([field, key]) => translate(pluralKey(key, report[field]), { count: report[field] }));
  return translate('hop.pptxIo.noticeSummary', { details: clauses.join(translate('hop.pptxIo.clauseSeparator')) });
}

/** Toast text for pictures the export could not store (undecodable data or a format nothing here can convert). */
export function buildSkippedImagesNotice(skippedImages: number, translate: Translate = t): string | null {
  return skippedImages > 0 ? translate(pluralKey('hop.pptxIo.exportSkippedImages', skippedImages), { count: skippedImages }) : null;
}
