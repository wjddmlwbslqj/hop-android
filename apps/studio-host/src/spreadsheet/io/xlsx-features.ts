/**
 * Content of a foreign `.xlsx` that HOP cannot keep when it saves the workbook again.
 * The reader tallies it while it opens the file; the UI turns the tally into ONE notice (ko/en) so the user can
 * decide to save a copy instead of replacing the original.
 */

export type DroppedKind =
  /** pictures, logos, scanned images */
  | 'picture'
  /** shapes, text boxes, connectors, SmartArt, slicers */
  | 'shape'
  /** charts of a kind HOP has no chart type for (scatter, radar, stock, bubble ...) and chart sheets */
  | 'chart'
  /** charts that open as a simpler chart (combination charts, stacked / percent-stacked groupings) */
  | 'chartSimplified'
  | 'pivotTable'
  /** Excel tables (ListObjects): the cells stay, the table style / filter buttons / structured references do not */
  | 'table'
  | 'hyperlink'
  | 'sparkline'
  | 'externalLink'
  /** conditional formatting rules other than colour scale, data bar, greater / less / equal, contains, duplicate */
  | 'conditionalFormat'
  /** newer data validations stored in the extension list */
  | 'dataValidation'
  | 'protection'
  /** hidden sheets are shown (HOP has no hidden sheets) */
  | 'hiddenSheet';

export interface DroppedFeature {
  kind: DroppedKind;
  count: number;
}

/** Display order of the notice. */
export const DROPPED_KIND_ORDER: readonly DroppedKind[] = [
  'picture',
  'shape',
  'chart',
  'chartSimplified',
  'pivotTable',
  'table',
  'hyperlink',
  'sparkline',
  'externalLink',
  'conditionalFormat',
  'dataValidation',
  'protection',
  'hiddenSheet',
];

export class FeatureTally {
  private readonly counts = new Map<DroppedKind, number>();

  add(kind: DroppedKind, count = 1): void {
    if (count > 0) this.counts.set(kind, (this.counts.get(kind) ?? 0) + count);
  }

  /** Non-empty kinds in notice order. */
  toList(): DroppedFeature[] {
    return DROPPED_KIND_ORDER.filter((kind) => this.counts.has(kind)).map((kind) => ({ kind, count: this.counts.get(kind) ?? 0 }));
  }
}

/** Counts the package parts that belong to features HOP does not read at all. */
export function tallyPackageParts(entries: ReadonlyMap<string, unknown>, tally: FeatureTally): void {
  let pivots = 0;
  let externals = 0;
  for (const name of entries.keys()) {
    if (/^xl\/pivotTables\/pivotTable\d+\.xml$/.test(name)) pivots += 1;
    else if (/^xl\/externalLinks\/externalLink\d+\.xml$/.test(name)) externals += 1;
  }
  tally.add('pivotTable', pivots);
  tally.add('externalLink', externals);
}
