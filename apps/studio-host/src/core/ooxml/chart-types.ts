/**
 * Neutral DrawingML chart model shared by the PPTX and XLSX codecs.
 *
 * The slide model (`ChartElement`) and the sheet model (`ChartSpec`) both map onto this shape,
 * so the part writer (`chart-write.ts`) and reader (`chart-read.ts`) never import either
 * workspace. Kinds are plain strings on purpose: this layer must not depend on the slide or sheet
 * chart type unions (they differ: slides have no area/doughnut yet).
 */

import { CHART_PALETTE } from '../../charts/chart-palette';

export type ChartPartKind = 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut';

export const CHART_PART_KINDS: readonly ChartPartKind[] = ['column', 'bar', 'line', 'area', 'pie', 'doughnut'];

/**
 * How the series of a column / bar / line / area chart combine. `clustered` is the default ("standard" for line/area in
 * DrawingML): bars side by side, lines on their own. Pie and doughnut charts ignore it.
 */
export type ChartGrouping = 'clustered' | 'stacked' | 'percentStacked';

export const CHART_GROUPINGS: readonly ChartGrouping[] = ['clustered', 'stacked', 'percentStacked'];

export function isChartGrouping(value: unknown): value is ChartGrouping {
  return typeof value === 'string' && (CHART_GROUPINGS as readonly string[]).includes(value);
}

/** Default series/slice palette: the one shared HOP palette (`charts/chart-palette.ts`). */
export const CHART_PART_PALETTE: readonly string[] = CHART_PALETTE;

export interface ChartPartCategories {
  /** Text shown for every point. */
  labels: readonly string[];
  /** Present when every category cell is a number (years, ids): written as numRef/numLit. */
  numbers?: ReadonlyArray<number | null>;
  /** Cell reference such as `Sheet1!$A$2:$A$6`. Omit for self-contained literal data. */
  ref?: string;
  /** numFmt of the category cells (numeric categories only). */
  formatCode?: string;
}

export interface ChartPartSeries {
  /** Display name. Empty string + no `nameRef` -> the `c:tx` element is omitted (Office shows "Series1"). */
  name: string;
  /** Cell reference of the series name cell, e.g. `Sheet1!$B$1`. */
  nameRef?: string;
  /** `#RRGGBB` (any other value falls back to the palette). */
  color: string;
  /** `null` = blank point (omitted from the cache so Office treats it as a gap). */
  values: ReadonlyArray<number | null>;
  /** Cell reference of the values, e.g. `Sheet1!$B$2:$B$6`. */
  valueRef?: string;
  formatCode?: string;
}

export interface ChartPartStyle {
  /** BCP-47 tag written to `c:lang` and text runs. */
  lang?: string;
  /** Default chart text size in points (applies through `c:txPr`). */
  fontSizePt?: number;
  /** Chart area fill/border as `#RRGGBB`. */
  areaFill?: string;
  areaLine?: string;
}

export interface ChartPartModel {
  kind: ChartPartKind;
  title: string;
  showLegend: boolean;
  categories: ChartPartCategories | null;
  series: readonly ChartPartSeries[];
  /** Pie/doughnut slice colours (index = category index). Defaults to the palette. */
  pointColors?: readonly string[];
  /** Column / bar / line / area only. Absent = clustered. */
  grouping?: ChartGrouping;
  /** `c:gapWidth` (0..500, % of the bar width) of column / bar charts. Absent = 150. */
  gapWidth?: number;
  /** `c:overlap` (-100..100) of column / bar charts. Absent = none, or 100 for stacked groupings. */
  overlap?: number;
  style?: ChartPartStyle;
}

/** What the reader recovers from a `c:chartSpace`. Unknown/unsupported chart groups give `kind: null`. */
export interface ParsedChartSeries {
  name: string;
  nameRef?: string;
  color?: string;
  /** `c:cat` formula of THIS series (undefined for literal data). */
  catRef?: string;
  valRef?: string;
  formatCode?: string;
  /** Category labels cached/literal in this series (index-aligned with `values`). */
  categories: string[];
  /** `true` when the categories came from a numeric source (`numRef`/`numLit`). */
  categoriesNumeric: boolean;
  values: Array<number | null>;
}

/**
 * What a chart plot area holds that the six neutral kinds cannot show exactly: another family (radar, scatter, bubble,
 * stock, surface) or several groups on one plot (a combo chart). `kind` / `series` are the best-effort stand-in with the
 * data intact; importers that must show something (PPTX) use it and tell the user, importers that skip unsupported
 * charts (XLSX) keep ignoring it.
 */
export interface ChartApproximation {
  reason: 'unsupported-kind' | 'combo';
  kind: ChartPartKind;
  series: ParsedChartSeries[];
  /** Local names of the chart groups in document order, e.g. `['barChart', 'lineChart']`. */
  groups: string[];
}

export interface ParsedChart {
  /** Kind of the FIRST supported group; null when the plot area has none (scatter, radar, ...). */
  kind: ChartPartKind | null;
  title: string;
  hasLegend: boolean;
  /** Series of the first supported group (empty when `kind` is null). */
  series: ParsedChartSeries[];
  /** Of the first supported group; absent for plain clustered / standard charts. */
  grouping?: Exclude<ChartGrouping, 'clustered'>;
  gapWidth?: number;
  overlap?: number;
  approximation?: ChartApproximation;
}
