/** Wording of the sheet -> slide hand-over results (toast text). Pure given `t`; no DOM. */
import { t } from '../../hop-i18n';
import type { TableCounts } from '../model/slide-sheet-link';
import type { ChartReceive, TableReceive } from './slide-sheet-receive';
import { pluralKey } from '../../hop-i18n/plural';

type Ok<T> = Extract<T, { ok: true }>;

/** "last 3 rows, last 2 columns" style list of what the import left out; '' when nothing was left out. */
export function describeLeftOut(counts: TableCounts): string {
  const parts: string[] = [];
  if (counts.rows > 0) parts.push(t(pluralKey('hop.slideSheetLink.cutRows', counts.rows), { n: String(counts.rows) }));
  if (counts.cols > 0) parts.push(t(pluralKey('hop.slideSheetLink.cutCols', counts.cols), { n: String(counts.cols) }));
  const left = parts.length ? t('hop.slideSheetLink.tableCut', { parts: parts.join(', ') }) : '';
  const cells = counts.cells > 0 ? t(pluralKey('hop.slideSheetLink.cutCells', counts.cells), { n: String(counts.cells) }) : '';
  return [left, cells].filter(Boolean).join(' ');
}

export function tableReceivedMessage(result: Ok<TableReceive>): string {
  const key = result.createdDeck ? 'hop.slideSheetLink.tableAddedNewDeck' : 'hop.slideSheetLink.tableAdded';
  const lines = [t(key, { n: String(result.slideIndex + 1), rows: String(result.rows), cols: String(result.cols) })];
  const leftOut = describeLeftOut(result.counts);
  if (leftOut) lines.push(leftOut);
  if (!result.fits) lines.push(t('hop.slideSheetLink.tableOverflow'));
  return lines.join('\n');
}

export function chartReceivedMessage(result: Ok<ChartReceive>): string {
  const key = result.createdDeck ? 'hop.slideSheetLink.chartAddedNewDeck' : 'hop.slideSheetLink.chartAdded';
  return t(key, { n: String(result.slideIndex + 1) });
}

export function receiveFailureMessage(kind: 'table' | 'chart'): string {
  return t(kind === 'table' ? 'hop.slideSheetLink.tableRejected' : 'hop.slideSheetLink.chartRejected');
}
