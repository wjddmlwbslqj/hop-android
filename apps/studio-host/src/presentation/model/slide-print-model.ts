/**
 * Slide print model (pure, no DOM): which slides, how many per page, the page orientation and the exact millimetre
 * boxes of every slide and notes block. The DOM builder (`ui/slide-print-dom.ts`) only places what this plan says, so
 * page counts, orientation and "a slide is never split across pages" are decided and unit-tested here.
 *
 *   resolvePrintRange     all / current / explicit slide numbers -> sorted 0-based indices
 *   parseSlideRangeText   "1-3, 5, 8-" -> indices (the dialog's custom range field)
 *   planSlidePrint        pages of slots (slide box + optional notes box), orientation chosen automatically
 */
import { PAPER_A4, MM_PER_PX, estimateTextLines, pageCssFor, pageGeometry, round, type Orientation, type PaperSize } from '../../spreadsheet/print/print-metrics';

export type SlidesPerPage = 1 | 2 | 4 | 6;
export const SLIDES_PER_PAGE_CHOICES: readonly SlidesPerPage[] = [1, 2, 4, 6];

export function normalizeSlidesPerPage(value: unknown): SlidesPerPage {
  const n = Number(value);
  return n === 2 || n === 4 || n === 6 ? n : 1;
}

export type PrintRange = { kind: 'all' } | { kind: 'current' } | { kind: 'indices'; indices: readonly number[] };

/** Sorted, unique, in-bounds 0-based slide indices of a range. Empty when the deck is empty or nothing is in bounds. */
export function resolvePrintRange(slideCount: number, activeIndex: number, range: PrintRange): number[] {
  if (!(slideCount > 0)) return [];
  if (range.kind === 'all') return Array.from({ length: slideCount }, (_, i) => i);
  if (range.kind === 'current') return [Math.min(slideCount - 1, Math.max(0, Math.trunc(activeIndex) || 0))];
  const set = new Set<number>();
  for (const raw of range.indices) {
    const i = Math.trunc(raw);
    if (Number.isFinite(i) && i >= 0 && i < slideCount) set.add(i);
  }
  return [...set].sort((a, b) => a - b);
}

export type RangeTextResult = { ok: true; indices: number[] } | { ok: false; reason: 'empty' | 'invalid' | 'outOfRange' };

const RANGE_SEPARATORS = /[\s,;]+/;

/**
 * "1-3, 5, 8-" (1-based, inclusive; an open end means "to the last slide", "-3" means "up to 3"). Full-width digits,
 * commas and dashes typed through a Korean / Japanese IME are normalized first. A reversed pair ("5-3") is read as 3-5.
 */
export function parseSlideRangeText(text: string, slideCount: number): RangeTextResult {
  const source = text.normalize('NFKC').replace(/[‐-―−~]/g, '-').trim();
  if (source === '') return { ok: false, reason: 'empty' };
  const picked = new Set<number>();
  for (const token of source.split(RANGE_SEPARATORS)) {
    if (token === '') continue;
    const m = /^(\d*)-(\d*)$/.exec(token) ?? /^(\d+)()$/.exec(token);
    if (!m || (m[1] === '' && m[2] === '')) return { ok: false, reason: 'invalid' };
    const single = !token.includes('-');
    let from = m[1] === '' ? 1 : Number(m[1]);
    let to = single ? from : m[2] === '' ? slideCount : Number(m[2]);
    if (from > to) [from, to] = [to, from];
    if (from < 1 || to > slideCount) return { ok: false, reason: 'outOfRange' };
    for (let n = from; n <= to; n += 1) picked.add(n - 1);
  }
  if (picked.size === 0) return { ok: false, reason: 'empty' };
  return { ok: true, indices: [...picked].sort((a, b) => a - b) };
}

/** "1-3, 5" for a sorted index list (the field's initial text). */
export function formatSlideRangeText(indices: readonly number[]): string {
  const parts: string[] = [];
  let i = 0;
  while (i < indices.length) {
    let j = i;
    while (j + 1 < indices.length && indices[j + 1] === indices[j] + 1) j += 1;
    parts.push(j > i ? `${indices[i] + 1}-${indices[j] + 1}` : String(indices[i] + 1));
    i = j + 1;
  }
  return parts.join(', ');
}

/** What the print dialog collects. `customText` is only read when `range` is 'custom'. */
export interface SlidePrintChoice {
  perPage: SlidesPerPage;
  includeNotes: boolean;
  range: 'all' | 'current' | 'custom';
  customText: string;
}

export const DEFAULT_PRINT_CHOICE: SlidePrintChoice = { perPage: 1, includeNotes: false, range: 'all', customText: '' };

export type ChoiceResolution = { ok: true; indices: number[] } | { ok: false; reason: 'noSlides' | 'empty' | 'invalid' | 'outOfRange' };

/** The slides a dialog choice prints, or why it prints nothing. */
export function resolvePrintChoice(choice: SlidePrintChoice, slideCount: number, activeIndex: number): ChoiceResolution {
  if (!(slideCount > 0)) return { ok: false, reason: 'noSlides' };
  if (choice.range === 'custom') {
    const parsed = parseSlideRangeText(choice.customText, slideCount);
    return parsed.ok ? { ok: true, indices: parsed.indices } : { ok: false, reason: parsed.reason };
  }
  return { ok: true, indices: resolvePrintRange(slideCount, activeIndex, { kind: choice.range }) };
}

export interface PrintBox {
  /** millimetres from the page's top-left corner */
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface PrintNotesBox extends PrintBox {
  text: string;
  fontPt: number;
  /** even at the smallest size the text is longer than the box (the rest is clipped) */
  truncated: boolean;
}

export interface PrintSlot {
  slideIndex: number;
  /** the slide's picture */
  box: PrintBox;
  /** CSS scale of the slide stage (the stage is `slideWidthPt` CSS px wide) that fills `box` */
  cssScale: number;
  notes: PrintNotesBox | null;
}

export interface PrintPagePlan {
  slots: PrintSlot[];
}

export interface SlidePrintPlan {
  orientation: Orientation;
  perPage: SlidesPerPage;
  pageWidthMm: number;
  pageHeightMm: number;
  marginMm: number;
  /** `@page { size; margin }` of the job */
  pageCss: string;
  pages: PrintPagePlan[];
  pageCount: number;
  slideCount: number;
  /** notes blocks are on the pages (asked for and at least one printed slide has notes) */
  notesIncluded: boolean;
  /** how many notes blocks are longer than their box even at the smallest font */
  notesTruncated: number;
}

export interface PrintSlideInput {
  index: number;
  notes: string;
}

export interface PlanInput {
  /** the slide stage size in CSS px (`deck.slideWidthPt` x `deck.slideHeightPt`) */
  slideWidth: number;
  slideHeight: number;
  slides: readonly PrintSlideInput[];
  perPage: SlidesPerPage;
  includeNotes: boolean;
  orientation?: Orientation | 'auto';
  paper?: PaperSize;
  marginMm?: number;
  gapMm?: number;
}

export const DEFAULT_PRINT_MARGIN_MM = 10;
export const DEFAULT_PRINT_GAP_MM = 6;
const NOTES_GAP_MM = 2.5;
const MIN_NOTES_BOX_MM = 8;
const MM_PER_PT = 25.4 / 72;
const NOTES_LINE_HEIGHT = 1.4;
/** share of a cell's height the slide may take when the notes go underneath */
const SLIDE_SHARE_WITH_NOTES = 0.6;

const NOTES_FONT_PT: Record<SlidesPerPage, { max: number; min: number }> = {
  1: { max: 12, min: 7 },
  2: { max: 10, min: 6.5 },
  4: { max: 8, min: 6 },
  6: { max: 7, min: 5.5 },
};

export function gridFor(perPage: SlidesPerPage, orientation: Orientation): { cols: number; rows: number } {
  const portrait = orientation === 'portrait';
  if (perPage === 2) return portrait ? { cols: 1, rows: 2 } : { cols: 2, rows: 1 };
  if (perPage === 4) return { cols: 2, rows: 2 };
  if (perPage === 6) return portrait ? { cols: 2, rows: 3 } : { cols: 3, rows: 2 };
  return { cols: 1, rows: 1 };
}

interface Cell {
  w: number;
  h: number;
}

/** Largest slide picture (mm per slide px) that fits the cell, leaving room for the notes underneath when asked. */
function fitScale(cell: Cell, slideW: number, slideH: number, withNotes: boolean): number {
  const boxH = withNotes ? Math.max(1, (cell.h - NOTES_GAP_MM) * SLIDE_SHARE_WITH_NOTES) : cell.h;
  return Math.min(cell.w / slideW, boxH / slideH);
}

function cellsFor(perPage: SlidesPerPage, orientation: Orientation, paper: PaperSize, marginMm: number, gapMm: number) {
  const geo = pageGeometry(paper, orientation, marginMm);
  const { cols, rows } = gridFor(perPage, orientation);
  const cell: Cell = {
    w: (geo.printableWidthMm - (cols - 1) * gapMm) / cols,
    h: (geo.printableHeightMm - (rows - 1) * gapMm) / rows,
  };
  return { geo, cols, rows, cell };
}

/** Notes font size: the largest of the range whose estimated line count fits the box. */
export function fitNotesFont(text: string, widthMm: number, heightMm: number, maxPt: number, minPt: number): { fontPt: number; truncated: boolean } {
  for (let pt = maxPt; pt >= minPt - 1e-6; pt -= 0.5) {
    const lines = estimateTextLines(text, widthMm, pt);
    if (lines * pt * MM_PER_PT * NOTES_LINE_HEIGHT <= heightMm) return { fontPt: pt, truncated: false };
  }
  return { fontPt: minPt, truncated: true };
}

function chooseOrientation(input: PlanInput, perPage: SlidesPerPage, paper: PaperSize, marginMm: number, gapMm: number, withNotes: boolean): Orientation {
  if (input.orientation === 'portrait' || input.orientation === 'landscape') return input.orientation;
  const scaleOf = (o: Orientation) => fitScale(cellsFor(perPage, o, paper, marginMm, gapMm).cell, input.slideWidth, input.slideHeight, withNotes);
  const portrait = scaleOf('portrait');
  const landscape = scaleOf('landscape');
  // A near tie goes to the page people expect: notes pages are portrait (a tall column for the text, within 12 % of the
  // best slide size); without notes a wide slide alone on a page is landscape and everything else portrait (within 2 %).
  const tolerance = withNotes ? 0.12 : 0.02;
  if (Math.abs(portrait - landscape) <= Math.max(portrait, landscape) * tolerance) {
    return !withNotes && perPage === 1 && input.slideWidth >= input.slideHeight ? 'landscape' : 'portrait';
  }
  return landscape > portrait ? 'landscape' : 'portrait';
}

export function planSlidePrint(input: PlanInput): SlidePrintPlan {
  const perPage = normalizeSlidesPerPage(input.perPage);
  const paper = input.paper ?? PAPER_A4;
  const marginMm = input.marginMm ?? DEFAULT_PRINT_MARGIN_MM;
  const gapMm = input.gapMm ?? DEFAULT_PRINT_GAP_MM;
  const slideW = Math.max(1, input.slideWidth);
  const slideH = Math.max(1, input.slideHeight);
  const notesIncluded = input.includeNotes && input.slides.some((s) => s.notes.trim() !== '');
  const orientation = chooseOrientation({ ...input, slideWidth: slideW, slideHeight: slideH }, perPage, paper, marginMm, gapMm, notesIncluded);
  const { geo, cols, cell } = cellsFor(perPage, orientation, paper, marginMm, gapMm);

  const scaleMm = fitScale(cell, slideW, slideH, notesIncluded);
  const picW = slideW * scaleMm;
  const picH = slideH * scaleMm;
  const fontRange = NOTES_FONT_PT[perPage];

  let notesTruncated = 0;
  const pages: PrintPagePlan[] = [];
  for (let start = 0; start < input.slides.length; start += perPage) {
    const slots: PrintSlot[] = [];
    input.slides.slice(start, start + perPage).forEach((slide, n) => {
      const col = n % cols;
      const row = Math.floor(n / cols);
      const cellX = marginMm + col * (cell.w + gapMm);
      const cellY = marginMm + row * (cell.h + gapMm);
      const x = cellX + (cell.w - picW) / 2;
      const y = notesIncluded ? cellY : cellY + (cell.h - picH) / 2;
      const box: PrintBox = { x: round(x), y: round(y), w: round(picW), h: round(picH) };
      let notes: PrintNotesBox | null = null;
      const text = slide.notes.trim();
      if (notesIncluded && text !== '') {
        const ny = y + picH + NOTES_GAP_MM;
        const nh = cellY + cell.h - ny;
        if (nh >= MIN_NOTES_BOX_MM) {
          const fit = fitNotesFont(text, cell.w, nh, fontRange.max, fontRange.min);
          if (fit.truncated) notesTruncated += 1;
          notes = { x: round(cellX), y: round(ny), w: round(cell.w), h: round(nh), text, fontPt: fit.fontPt, truncated: fit.truncated };
        }
      }
      slots.push({ slideIndex: slide.index, box, cssScale: scaleMm / MM_PER_PX, notes });
    });
    pages.push({ slots });
  }

  return {
    orientation,
    perPage,
    pageWidthMm: round(geo.pageWidthMm),
    pageHeightMm: round(geo.pageHeightMm),
    marginMm,
    pageCss: pageCssFor(geo, 0),
    pages,
    pageCount: pages.length,
    slideCount: input.slides.length,
    notesIncluded,
    notesTruncated,
  };
}
