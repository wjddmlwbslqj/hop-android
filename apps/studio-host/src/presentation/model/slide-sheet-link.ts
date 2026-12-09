/**
 * Slide <-> shared side sheet / sheet workspace, pure part: where new tables and charts land, how an edited sheet
 * result becomes an element or an in-place patch, and how the import counts are described.
 *
 * Everything here is DOM-free and i18n-free (the labels arrive as parameters), so the placement rules and the
 * identity guarantees ("edit in sheet keeps id, position, rotation, animation, z-order") are unit-tested in node.
 *
 *   tableForSlide(snapshot, deck, opts)             -> new table fitted inside the slide (+ truncation, fits)
 *   updateTableForSlide(el, snapshot, deck, opts)   -> the same table after an edit (+ truncation, fits)
 *   tablePatch(next) / chartPatch(spec)             -> `replaceElement` patches (one undo step)
 *   chartElementFromSpec(spec, deck, opts)          -> new chart element (kind mapped exactly)
 *   chartSpecFromElement(el)                        -> ChartSpec to reopen a slide chart in the side sheet
 */
import { CHART_PALETTE } from '../../charts/chart-palette';
import { chartSpecToSlideFields, normalizeChartSpec, slideChartToSpec, type ChartSpec } from '../../charts/chart-spec';
import type { TableSnapshot } from '../../spreadsheet/transfer/types';
import {
  tableFromSnapshotDetailed,
  updateTableElementFromSnapshot,
  type TableImportResult,
} from '../io/table-import';
import type { SlideElementPatch } from './slide-edit-ops';
import {
  createBlankDeck,
  createChartElement,
  createSlideFromLayout,
  type ChartElement,
  type PresentationDeck,
  type Slide,
  type SlideElement,
  type TableElement,
} from './slide-model';
import { pickFreeBox } from './slide-placement';
import { getSlideTheme, type SlideTheme } from './themes';

export interface SlideSize {
  widthPt: number;
  heightPt: number;
}

export interface PlacementBox {
  x: number;
  y: number;
  w: number;
  h: number;
}

export function slideSizeOf(deck: Pick<PresentationDeck, 'slideWidthPt' | 'slideHeightPt'>): SlideSize {
  return { widthPt: deck.slideWidthPt, heightPt: deck.slideHeightPt };
}

/** Largest chart a new chart gets; bigger slides do not make a 3-series chart more readable. */
const CHART_MAX_W = 700;
const CHART_MAX_H = 400;
const CONTENT_TOP = 120;
const SLIDE_BOTTOM_MARGIN = 16;

/** The content area of a "title + content" slide: below the title, inside the side margins. */
export function contentBox(size: SlideSize): PlacementBox {
  const margin = Math.round(size.widthPt * 0.075);
  return { x: margin, y: CONTENT_TOP, w: size.widthPt - margin * 2, h: Math.max(60, size.heightPt - 168) };
}

/** Centred chart box inside the content area. */
export function chartBox(size: SlideSize): PlacementBox {
  const area = contentBox(size);
  const w = Math.min(CHART_MAX_W, area.w);
  const h = Math.min(CHART_MAX_H, area.h);
  return { x: Math.round(area.x + (area.w - w) / 2), y: area.y, w, h };
}

/** Series colours offered to the side sheet so new series match the deck theme. */
export function themeChartPalette(theme: SlideTheme): string[] {
  return [theme.accent1, theme.accent2, theme.accent3, ...CHART_PALETTE.slice(3)];
}

export interface TableForSlideOptions {
  headerRow?: boolean;
  /** localized default element name */
  name?: string;
  /** the slide that receives the table: it lands where nothing is (see `slide-placement.ts`); absent = default box */
  slide?: Pick<Slide, 'elements'>;
}

function themeOf(deck: Pick<PresentationDeck, 'themeId'>): SlideTheme {
  return getSlideTheme(deck.themeId);
}

/** A new table fitted inside the slide with the deck theme (see `io/table-import.ts` for the colour / merge rules). */
export function tableForSlide(
  snapshot: TableSnapshot,
  deck: Pick<PresentationDeck, 'slideWidthPt' | 'slideHeightPt' | 'themeId'>,
  options: TableForSlideOptions = {},
): TableImportResult {
  const base = {
    slide: slideSizeOf(deck),
    theme: themeOf(deck),
    ...(options.headerRow !== undefined ? { headerRow: options.headerRow } : {}),
    ...(options.name ? { name: options.name } : {}),
  };
  const first = tableFromSnapshotDetailed(snapshot, base);
  if (!options.slide) return first;
  // the table's natural size is only known after the first layout: move it, or lay it out again in a smaller free box
  const free = pickFreeBox(options.slide, deck, { w: first.element.w, h: first.element.h, preferred: first.element });
  if (free.strategy === 'centered') return first;
  if (free.strategy === 'free') return { ...first, element: { ...first.element, x: free.x, y: free.y } };
  return tableFromSnapshotDetailed(snapshot, { ...base, box: { x: free.x, y: free.y, w: free.w, h: free.h } });
}

/** Column widths scaled so that they add up to `total` (the sheet's pixel widths only give the proportions). */
function fitWidths(widths: readonly number[] | undefined, cols: number, total: number): number[] {
  const known = (widths ?? []).filter((w) => Number.isFinite(w) && w > 0);
  const average = known.length ? known.reduce((a, b) => a + b, 0) / known.length : 1;
  const natural = Array.from({ length: cols }, (_v, c) => {
    const w = widths?.[c];
    return typeof w === 'number' && Number.isFinite(w) && w > 0 ? w : average;
  });
  const sum = natural.reduce((a, b) => a + b, 0) || cols;
  return natural.map((w) => (w / sum) * total);
}

/** Row heights of the table being edited: existing rows keep theirs, added rows get the average. */
function keepRowHeights(el: TableElement, rows: number): number[] {
  const old = el.rows.map((r) => (typeof r.height === 'number' && r.height > 0 ? r.height : el.h / Math.max(1, el.rows.length)));
  const average = old.length ? old.reduce((a, b) => a + b, 0) / old.length : 36;
  return Array.from({ length: rows }, (_v, r) => old[r] ?? average);
}

/**
 * An edited snapshot applied to an existing table: identity, position and width stay, existing rows keep their
 * heights (the side sheet's own row heights say nothing about the slide) and the sheet's column widths give the
 * proportions (see `updateTableElementFromSnapshot`).
 */
export function updateTableForSlide(
  el: TableElement,
  snapshot: TableSnapshot,
  deck: Pick<PresentationDeck, 'slideWidthPt' | 'slideHeightPt' | 'themeId'>,
  options: TableForSlideOptions = {},
): TableImportResult {
  const fitted: TableSnapshot = {
    ...snapshot,
    colWidthsPx: fitWidths(snapshot.colWidthsPx, Math.max(1, snapshot.cols), el.w),
    rowHeightsPx: keepRowHeights(el, snapshot.rows),
  };
  // Added rows may grow the table down to the bottom edge of the slide; only then do the rows get squeezed.
  const room = Math.max(el.h, deck.slideHeightPt - el.y - SLIDE_BOTTOM_MARGIN);
  return updateTableElementFromSnapshot(el, fitted, {
    slide: slideSizeOf(deck),
    theme: themeOf(deck),
    box: { h: room },
    ...(options.headerRow !== undefined ? { headerRow: options.headerRow } : {}),
  });
}

/** The fields of an updated table that `replaceElement` must write (everything else is identity / placement). */
export function tablePatch(next: TableElement): SlideElementPatch {
  return {
    rows: next.rows,
    colWidths: next.colWidths,
    w: next.w,
    h: next.h,
    ...(next.headerRow !== undefined ? { headerRow: next.headerRow } : {}),
    ...(next.stripedRows !== undefined ? { stripedRows: next.stripedRows } : {}),
  };
}

export interface ChartElementOptions {
  theme?: SlideTheme;
  /** UI language of the default element name (required: no Korean default in an English UI, jr-06) */
  lang: 'ko' | 'en';
  name?: string;
  id?: string;
  box?: Partial<PlacementBox>;
  /** the slide that receives the chart: it lands where nothing is (see `slide-placement.ts`); absent = default box */
  slide?: Pick<Slide, 'elements'>;
}

/** A new chart element from a spec. Every `ChartKind` has a slide equivalent, so the kind is mapped exactly. */
export function chartElementFromSpec(
  spec: ChartSpec,
  deck: Pick<PresentationDeck, 'slideWidthPt' | 'slideHeightPt' | 'themeId'>,
  options: ChartElementOptions,
): ChartElement {
  const fields = chartSpecToSlideFields(spec);
  const wanted = chartBox(slideSizeOf(deck));
  const free = options.slide ? pickFreeBox(options.slide, deck, { ...wanted, preferred: wanted }) : wanted;
  const box = { x: free.x, y: free.y, w: free.w, h: free.h, ...options.box };
  return createChartElement(fields.chartType, options.theme ?? themeOf(deck), options.lang, {
    title: fields.title,
    categories: fields.categories,
    series: fields.series,
    showLegend: fields.showLegend,
    ...box,
    ...(options.name ? { name: options.name } : {}),
    ...(options.id ? { id: options.id } : {}),
  });
}

/** The data fields of an edited chart; geometry, rotation, animation and z-order are never part of the patch. */
export function chartPatch(spec: ChartSpec): SlideElementPatch {
  const fields = chartSpecToSlideFields(spec);
  return {
    chartType: fields.chartType,
    title: fields.title,
    categories: fields.categories,
    series: fields.series,
    showLegend: fields.showLegend,
  };
}

export function chartSpecFromElement(el: ChartElement): ChartSpec {
  return slideChartToSpec(el);
}

/**
 * A chart transfer from another workspace: both `legend` (ChartSpec) and `showLegend` (hub payload) are accepted;
 * the spec is normalised (caps, finite numbers, safe colours) because it crossed a workspace boundary.
 */
export function chartSpecFromTransfer(spec: ChartSpec & { showLegend?: boolean }): ChartSpec {
  const legend = typeof spec.showLegend === 'boolean' ? spec.showLegend : spec.legend;
  const { showLegend: _ignored, ...rest } = spec;
  return normalizeChartSpec({ ...rest, ...(legend !== undefined ? { legend } : {}) });
}

/** `{headers, rows}` of the legacy sheet import (visible text only) as a plain snapshot, first row = header row. */
export function snapshotFromLegacyTable(table: { headers: readonly string[]; rows: ReadonlyArray<readonly string[]> }): TableSnapshot {
  const cols = Math.max(1, table.headers.length, ...table.rows.map((r) => r.length));
  const lines = [table.headers, ...table.rows];
  return {
    rows: lines.length,
    cols,
    cells: lines.map((line) => Array.from({ length: cols }, (_v, c) => ({ text: String(line[c] ?? '') }))),
  };
}

export interface TableCounts {
  rows: number;
  cols: number;
  cells: number;
}

/** What the import left out: dropped rows/columns (importer caps + the sheet's own send caps) and shortened cells. */
export function addCounts(a: TableCounts, b: Partial<TableCounts> | undefined): TableCounts {
  const n = (v: unknown): number => (typeof v === 'number' && Number.isFinite(v) ? Math.max(0, Math.trunc(v)) : 0);
  return { rows: a.rows + n(b?.rows), cols: a.cols + n(b?.cols), cells: a.cells + n(b?.cells) };
}

export const NO_COUNTS: TableCounts = { rows: 0, cols: 0, cells: 0 };

export function hasCounts(c: TableCounts): boolean {
  return c.rows > 0 || c.cols > 0 || c.cells > 0;
}

export interface LocatedElement {
  slideId: string;
  slideIndex: number;
  element: SlideElement;
}

/** The element with this id on any slide of the deck (ids are unique per deck), or null. */
export function findElementInDeck(deck: Pick<PresentationDeck, 'slides'>, elementId: string): LocatedElement | null {
  for (let slideIndex = 0; slideIndex < deck.slides.length; slideIndex += 1) {
    const slide = deck.slides[slideIndex];
    const element = slide.elements.find((el) => el.id === elementId);
    if (element) return { slideId: slide.id, slideIndex, element };
  }
  return null;
}

/** A blank one-slide deck for data arriving from the sheet before the user ever opened the slides. */
export function createImportDeck(lang: 'ko' | 'en'): PresentationDeck {
  const deck = createBlankDeck(lang);
  deck.slides = [createSlideFromLayout('blank', getSlideTheme(deck.themeId), lang, deck.slideWidthPt, deck.slideHeightPt)];
  deck.activeSlideIndex = 0;
  return deck;
}
