import type { ConversionNotice } from '../../core/format-conversion';

/** Content kinds a `.xls` read or write may not carry over; each maps to one `hop.xlsLegacy.*` message. */
export const XLS_NOTICE_KINDS = [
  'formulas',
  'charts',
  'drawings',
  'comments',
  'conditionalFormats',
  'validations',
  'hyperlinks',
  'filters',
  'names',
  'macros',
  'hiddenSheets',
  'formatting',
  'dates1904',
  'clippedCells',
  'clippedText',
] as const;

export type XlsNoticeKind = (typeof XLS_NOTICE_KINDS)[number];

/** Counts per notice kind of content a `.xls` read or write could not carry over. */
export type XlsDropTally = Map<string, number>;

export function tally(drops: XlsDropTally, kind: XlsNoticeKind, by = 1): void {
  if (by > 0) drops.set(kind, (drops.get(kind) ?? 0) + by);
}

const KEYS: Record<XlsNoticeKind, string> = {
  formulas: 'hop.xlsLegacy.formulasAsValues',
  charts: 'hop.xlsLegacy.chartsDropped',
  drawings: 'hop.xlsLegacy.drawingsDropped',
  comments: 'hop.xlsLegacy.commentsDropped',
  conditionalFormats: 'hop.xlsLegacy.conditionalDropped',
  validations: 'hop.xlsLegacy.validationsDropped',
  hyperlinks: 'hop.xlsLegacy.hyperlinksDropped',
  filters: 'hop.xlsLegacy.filtersDropped',
  names: 'hop.xlsLegacy.namesDropped',
  macros: 'hop.xlsLegacy.macrosDropped',
  hiddenSheets: 'hop.xlsLegacy.hiddenSheetsShown',
  formatting: 'hop.xlsLegacy.formattingDropped',
  dates1904: 'hop.xlsLegacy.dates1904',
  clippedCells: 'hop.xlsLegacy.cellsClipped',
  clippedText: 'hop.xlsLegacy.textClipped',
};

/** One notice per kind that occurred, in a stable order, with the number of affected items. */
export function noticesFromTally(drops: ReadonlyMap<string, number>): ConversionNotice[] {
  return XLS_NOTICE_KINDS.filter((kind) => (drops.get(kind) ?? 0) > 0).map((kind) => ({
    key: KEYS[kind],
    params: { count: drops.get(kind) ?? 0 },
  }));
}
