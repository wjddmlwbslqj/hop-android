/**
 * Neutral chart model shared by Slides, Sheets and document-inserted graphics.
 *
 *   ChartSpec  <->  slide ChartElement fields   (presentation/model/slide-model.ts)
 *   ChartSpec  <->  sheet chart type + data      (spreadsheet/ui/sheet-charts.ts, engine/workbook-model.ts)
 *
 * Everything here is PURE (no DOM). `column` = vertical bars, `bar` = horizontal bars (model names of
 * both apps; the UI labels them "세로 막대" / "가로 막대").
 */
import type { SlideChartSeries, SlideChartType } from '../presentation/model/slide-model';
import type { ChartType as SheetChartType } from '../spreadsheet/engine/workbook-model';
import { CHART_PALETTE } from './chart-palette';
import { clipText, finiteNumber, isSafeColor } from './svg-util';

export type ChartKind = 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut';

export const CHART_KINDS: readonly ChartKind[] = ['column', 'bar', 'line', 'area', 'pie', 'doughnut'];

export interface ChartSeriesSpec {
  name: string;
  values: number[];
  color?: string;
}

export interface ChartSpec {
  kind: ChartKind;
  title?: string;
  categories: string[];
  series: ChartSeriesSpec[];
  legend?: boolean;
  palette?: readonly string[];
}

/** Alias of the one shared palette (`chart-palette.ts`); kept for the existing import sites. */
export const DEFAULT_CHART_PALETTE: readonly string[] = CHART_PALETTE;

export const MAX_CHART_CATEGORIES = 120;
export const MAX_CHART_SERIES = 24;
const MAX_LABEL_CHARS = 120;

export interface ChartTruncation {
  /** categories kept, present only when categories were dropped */
  categories?: number;
  /** series kept, present only when series were dropped */
  series?: number;
}

/** Null when the spec fits the caps; otherwise what `normalizeChartSpec` keeps (jr-05 notice). */
export function chartSpecTruncation(spec: ChartSpec): ChartTruncation | null {
  const series = Array.isArray(spec.series) ? spec.series : [];
  const longest = series.reduce((max, s) => Math.max(max, Array.isArray(s?.values) ? s.values.length : 0), 0);
  const categories = Math.max(Array.isArray(spec.categories) ? spec.categories.length : 0, longest);
  const cut: ChartTruncation = {
    ...(categories > MAX_CHART_CATEGORIES ? { categories: MAX_CHART_CATEGORIES } : {}),
    ...(series.length > MAX_CHART_SERIES ? { series: MAX_CHART_SERIES } : {}),
  };
  return cut.categories === undefined && cut.series === undefined ? null : cut;
}

export function isChartKind(value: unknown): value is ChartKind {
  return typeof value === 'string' && (CHART_KINDS as readonly string[]).includes(value);
}

export function isCircularKind(kind: ChartKind): boolean {
  return kind === 'pie' || kind === 'doughnut';
}

/** Series color, falling back to the palette when missing or not a safe color. */
export function pickChartColor(color: unknown, index: number, palette: readonly string[] = DEFAULT_CHART_PALETTE): string {
  if (isSafeColor(color)) return color.trim();
  const list = palette.length ? palette : DEFAULT_CHART_PALETTE;
  return list[((index % list.length) + list.length) % list.length];
}

function cleanLabel(value: unknown, fallback: string): string {
  const text = typeof value === 'string' ? value : value === undefined || value === null ? '' : String(value);
  return clipText(text, MAX_LABEL_CHARS) || fallback;
}

/**
 * Returns a sanitized copy: kind validated, caps applied, labels clipped, every value finite, every series the
 * same length as `categories`, missing categories named "1..n", unsafe colors dropped (renderer uses the palette).
 */
export function normalizeChartSpec(spec: ChartSpec): ChartSpec {
  const kind: ChartKind = isChartKind(spec.kind) ? spec.kind : 'column';
  const rawSeries = (Array.isArray(spec.series) ? spec.series : []).slice(0, MAX_CHART_SERIES);
  const longest = rawSeries.reduce((max, s) => Math.max(max, Array.isArray(s?.values) ? s.values.length : 0), 0);
  const count = Math.min(MAX_CHART_CATEGORIES, Math.max(Array.isArray(spec.categories) ? spec.categories.length : 0, longest));
  const rawCategories = Array.isArray(spec.categories) ? spec.categories : [];
  const categories = Array.from({ length: count }, (_v, i) => cleanLabel(rawCategories[i], String(i + 1)));
  const series = rawSeries.map((s, idx) => ({
    name: cleanLabel(s?.name, `S${idx + 1}`),
    values: Array.from({ length: count }, (_v, i) => finiteNumber(Array.isArray(s?.values) ? s.values[i] : 0)),
    ...(isSafeColor(s?.color) ? { color: s.color.trim() } : {}),
  }));
  const palette = Array.isArray(spec.palette) ? spec.palette.filter(isSafeColor).map((c) => c.trim()) : [];
  return {
    kind,
    ...(spec.title ? { title: clipText(String(spec.title), MAX_LABEL_CHARS) } : {}),
    categories,
    series,
    legend: spec.legend !== false,
    ...(palette.length ? { palette } : {}),
  };
}

/** Compact JSON for embedding next to an inserted picture (alt text carrier, see HOP-GRAPHIC/1 in the brief). */
export function chartSpecToJson(spec: ChartSpec): string {
  return JSON.stringify(normalizeChartSpec(spec));
}

/** Strict parse of untrusted JSON (document alt text). Returns null instead of throwing. */
export function parseChartSpecJson(json: string): ChartSpec | null {
  let raw: unknown;
  try {
    raw = JSON.parse(json);
  } catch {
    return null;
  }
  if (!raw || typeof raw !== 'object') return null;
  const obj = raw as Record<string, unknown>;
  if (!isChartKind(obj.kind) || !Array.isArray(obj.categories) || !Array.isArray(obj.series)) return null;
  const series = (obj.series as unknown[]).map((entry) => {
    const s = (entry && typeof entry === 'object' ? entry : {}) as Record<string, unknown>;
    return {
      name: typeof s.name === 'string' ? s.name : '',
      values: Array.isArray(s.values) ? (s.values as unknown[]).map((v) => finiteNumber(v)) : [],
      ...(typeof s.color === 'string' ? { color: s.color } : {}),
    };
  });
  return normalizeChartSpec({
    kind: obj.kind,
    title: typeof obj.title === 'string' ? obj.title : undefined,
    categories: (obj.categories as unknown[]).map((c) => (typeof c === 'string' ? c : String(c ?? ''))),
    series,
    legend: obj.legend !== false,
    palette: Array.isArray(obj.palette) ? (obj.palette as unknown[]).filter((c): c is string => typeof c === 'string') : undefined,
  });
}

// ---------------------------------------------------------------------------------------------------
// Slide adapter. Slide charts carry the same six kinds as the neutral spec (`SlideChartType` === `ChartKind`).
// ---------------------------------------------------------------------------------------------------

export interface SlideChartFields {
  chartType: SlideChartType;
  title: string;
  categories: string[];
  series: SlideChartSeries[];
  showLegend: boolean;
}

export function slideChartTypeToKind(type: SlideChartType): ChartKind {
  return isChartKind(type) ? type : 'column';
}

/**
 * Every neutral kind has a slide equivalent now; `exact` stays in the result for callers that predate area/doughnut
 * slide charts (it is `false` only for a value that is not a known kind, which falls back to a column chart).
 */
export function chartKindToSlideChartType(kind: ChartKind): { type: SlideChartType; exact: boolean } {
  return isChartKind(kind) ? { type: kind, exact: true } : { type: 'column', exact: false };
}

export function slideChartToSpec(fields: SlideChartFields): ChartSpec {
  return normalizeChartSpec({
    kind: slideChartTypeToKind(fields.chartType),
    title: fields.title,
    categories: fields.categories,
    series: fields.series.map((s) => ({ name: s.name, values: s.values, color: s.color })),
    legend: fields.showLegend,
  });
}

export function chartSpecToSlideFields(spec: ChartSpec): SlideChartFields & { exact: boolean } {
  const clean = normalizeChartSpec(spec);
  const mapped = chartKindToSlideChartType(clean.kind);
  return {
    chartType: mapped.type,
    exact: mapped.exact,
    title: clean.title ?? '',
    categories: clean.categories,
    series: clean.series.map((s, idx) => ({ name: s.name, values: s.values, color: pickChartColor(s.color, idx, clean.palette) })),
    showLegend: clean.legend !== false,
  };
}

// ---------------------------------------------------------------------------------------------------
// Sheet adapter. Sheet chart types are exactly the six ChartKind names; the sheet stores only a data range, the
// numbers are extracted from cells (structure below matches the private ExtractedSeries of sheet-charts.ts).
// ---------------------------------------------------------------------------------------------------

export interface SheetChartData {
  categories: string[];
  series: Array<{ name: string; values: number[]; color: string }>;
}

export function sheetChartTypeToKind(type: SheetChartType): ChartKind {
  return isChartKind(type) ? type : 'column';
}

export function chartKindToSheetChartType(kind: ChartKind): SheetChartType {
  return isChartKind(kind) ? kind : 'column';
}

export function sheetChartToSpec(sheet: { type: SheetChartType; title: string }, data: SheetChartData): ChartSpec {
  return normalizeChartSpec({
    kind: sheetChartTypeToKind(sheet.type),
    title: sheet.title,
    categories: data.categories,
    series: data.series.map((s) => ({ name: s.name, values: s.values, color: s.color })),
    legend: true,
  });
}

export function chartSpecToSheetChart(spec: ChartSpec): { type: SheetChartType; title: string; data: SheetChartData } {
  const clean = normalizeChartSpec(spec);
  return {
    type: chartKindToSheetChartType(clean.kind),
    title: clean.title ?? '',
    data: {
      categories: clean.categories,
      series: clean.series.map((s, idx) => ({ name: s.name, values: s.values, color: pickChartColor(s.color, idx, clean.palette) })),
    },
  };
}
