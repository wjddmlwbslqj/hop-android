/**
 * Sheet -> slide hand-over, host side: put a received table / chart on the CURRENT slide.
 *
 * Used by the hub receivers (`host/bridges/slide-bridge.ts`, sheet "send to slide") and by the ribbon imports
 * ("Sheet table" / "Sheet chart"). No DOM and no toasts: the caller words the outcome (see slide-sheet-messages.ts).
 * The slide host may be hidden (the user stays in the sheet workspace) and may still hold its boot placeholder
 * deck; `ensureUserDeck()` swaps that for a blank deck first, a deck the user already worked with is never touched.
 */
import { getLocale } from '@/upstream/i18n';
import { isChartKind, type ChartSpec } from '../../charts/chart-spec';
import { isTableSnapshot, type ChartTransfer, type TableSnapshot } from '../../host/workspace-transfer';
import type { TableSnapshot as SheetTableSnapshot } from '../../spreadsheet/transfer/types';
import type { SlideSelection } from '../model/slide-edit-ops';
import { findSlideById } from '../model/slide-edit-ops';
import type { ChartElement, PresentationDeck, SlideElement } from '../model/slide-model';
import { occupiedRects, overlapArea } from '../model/slide-placement';
import {
  addCounts,
  chartElementFromSpec,
  chartSpecFromTransfer,
  NO_COUNTS,
  tableForSlide,
  type TableCounts,
} from '../model/slide-sheet-link';

/** The part of `PresentationHostController` the receivers need (structural, so tests can pass a fake). */
export interface SlideImportHost {
  isVisible(): boolean;
  getDeck(): PresentationDeck;
  getSelection(): SlideSelection;
  addElement(slideId: string, element: SlideElement): boolean;
  /** Replaces the boot placeholder deck with a blank one when the user never worked with the slides; true when it did. */
  ensureUserDeck(): boolean;
  /** a blank slide after the current one becomes the current one; absent = the receiver never adds slides */
  insertBlankSlide?(): boolean;
}

/** The UI language: default chart texts / names follow it (jr-06). */
function uiLang(): 'ko' | 'en' {
  return getLocale() === 'en' ? 'en' : 'ko';
}

/** Area of existing content the element would cover (0 = it landed on free space). */
function coveredArea(slide: { elements: SlideElement[] }, el: Pick<SlideElement, 'x' | 'y' | 'w' | 'h'>): number {
  return occupiedRects(slide).reduce((sum, rect) => sum + overlapArea(rect, el), 0);
}

export type ReceiveFailure = 'invalid' | 'no-slide';

export interface ReceiveBase {
  /** 0-based index of the slide that got the element */
  slideIndex: number;
  slideCount: number;
  /** a blank deck was created because the slides were never opened */
  createdDeck: boolean;
  /** the slide workspace is on screen */
  visible: boolean;
}

export type TableReceive =
  | (ReceiveBase & { ok: true; rows: number; cols: number; counts: TableCounts; fits: boolean })
  | { ok: false; reason: ReceiveFailure };

export type ChartReceive =
  | (ReceiveBase & { ok: true; kind: ChartSpec['kind']; series: number; categories: number })
  | { ok: false; reason: ReceiveFailure };

export interface TableReceiveOptions {
  /** localized default element name */
  name: string;
  /** rows / columns the sender already left out (the sheet's own cap), added to the importer's counts */
  sourceCounts?: Partial<TableCounts>;
}

function sheetCountsOf(snapshot: TableSnapshot): Partial<TableCounts> | undefined {
  return (snapshot as SheetTableSnapshot).truncated;
}

/** Table around the sheet selection -> new table on the current slide (fitted, theme colours, one undo step). */
export function receiveTable(host: SlideImportHost, snapshot: unknown, options: TableReceiveOptions): TableReceive {
  if (!isTableSnapshot(snapshot)) return { ok: false, reason: 'invalid' };
  const createdDeck = host.ensureUserDeck();
  const selection = host.getSelection();
  const target = findSlideById(host.getDeck(), selection.slideId)?.slide;
  const imported = tableForSlide(snapshot as SheetTableSnapshot, host.getDeck(), { name: options.name, ...(target ? { slide: target } : {}) });
  if (!selection.slideId || !host.addElement(selection.slideId, imported.element)) return { ok: false, reason: 'no-slide' };
  const dropped = addCounts(addCounts(NO_COUNTS, imported.truncated), options.sourceCounts);
  return {
    ok: true,
    slideIndex: selection.slideIndex,
    slideCount: host.getDeck().slides.length,
    createdDeck,
    visible: host.isVisible(),
    rows: imported.element.rows.length,
    cols: imported.element.colWidths.length,
    counts: dropped,
    fits: imported.fits,
  };
}

/** The sender's own truncation of a table it sent (for the "left out" message when the sheet does not say it itself). */
export function senderCounts(snapshot: unknown): Partial<TableCounts> | undefined {
  return isTableSnapshot(snapshot) ? sheetCountsOf(snapshot) : undefined;
}

function isChartPayload(value: unknown): value is ChartTransfer {
  const spec = (value as Partial<ChartTransfer> | null)?.spec as Partial<ChartSpec> | undefined;
  return Boolean(spec) && isChartKind(spec?.kind) && Array.isArray(spec?.categories) && Array.isArray(spec?.series);
}

/**
 * The chart on the current slide where nothing is (slide-placement); a slide with no free area for it gets the chart on
 * a new blank slide after it instead of covering the title / table (jr-16).
 */
function placeChart(host: SlideImportHost, spec: ChartSpec): { selection: SlideSelection; element: ChartElement } {
  const build = (selection: SlideSelection) => {
    const target = findSlideById(host.getDeck(), selection.slideId)?.slide;
    const element = chartElementFromSpec(spec, host.getDeck(), { lang: uiLang(), ...(target ? { slide: target } : {}) });
    return { selection, element, target };
  };
  const first = build(host.getSelection());
  if (!first.target || coveredArea(first.target, first.element) <= 1 || !host.insertBlankSlide?.()) return first;
  return build(host.getSelection());
}

/** `{spec, sourceLabel}` of the sheet -> new chart on the current slide (kind mapped exactly, one undo step). */
export function receiveChart(host: SlideImportHost, payload: unknown): ChartReceive {
  if (!isChartPayload(payload)) return { ok: false, reason: 'invalid' };
  const spec = chartSpecFromTransfer(payload.spec as ChartSpec & { showLegend?: boolean });
  if (spec.series.length === 0) return { ok: false, reason: 'invalid' };
  const createdDeck = host.ensureUserDeck();
  const { selection, element } = placeChart(host, spec);
  if (!selection.slideId || !host.addElement(selection.slideId, element)) return { ok: false, reason: 'no-slide' };
  return {
    ok: true,
    slideIndex: selection.slideIndex,
    slideCount: host.getDeck().slides.length,
    createdDeck,
    visible: host.isVisible(),
    kind: spec.kind,
    series: spec.series.length,
    categories: spec.categories.length,
  };
}
