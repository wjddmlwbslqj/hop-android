/** Pure page geometry, text-height estimates and pagination for sheet printing. */

export const MM_PER_PX = 25.4 / 96;
const MM_PER_PT = 25.4 / 72;
const LINE_HEIGHT = 1.35;
const CELL_PADDING_MM = 1.1;

export type Orientation = 'portrait' | 'landscape';

export interface PaperSize {
  /** Portrait width. */
  widthMm: number;
  /** Portrait height. */
  heightMm: number;
}

export const PAPER_A4: PaperSize = { widthMm: 210, heightMm: 297 };
export const PAPER_LETTER: PaperSize = { widthMm: 215.9, heightMm: 279.4 };

export interface PageGeometry {
  orientation: Orientation;
  pageWidthMm: number;
  pageHeightMm: number;
  printableWidthMm: number;
  printableHeightMm: number;
}

export function pxToMm(px: number): number {
  return px * MM_PER_PX;
}

export function pageGeometry(paper: PaperSize, orientation: Orientation, marginMm: number): PageGeometry {
  const landscape = orientation === 'landscape';
  const pageWidthMm = landscape ? paper.heightMm : paper.widthMm;
  const pageHeightMm = landscape ? paper.widthMm : paper.heightMm;
  return {
    orientation,
    pageWidthMm,
    pageHeightMm,
    printableWidthMm: Math.max(10, pageWidthMm - marginMm * 2),
    printableHeightMm: Math.max(10, pageHeightMm - marginMm * 2),
  };
}

export interface LayoutChoice {
  orientation: Orientation;
  /** Multiplier applied to column widths so the table fits the page width. */
  colScale: number;
  /** Multiplier for fonts and row heights (never below `minScale`). */
  fontScale: number;
  /** True when columns had to be squeezed below `minScale` to fit (text will wrap). */
  squeezed: boolean;
}

/**
 * Picks orientation and scale for a table of `totalWidthMm`. 'auto' prefers portrait when it fits
 * at 75 % or better, otherwise landscape. Columns always shrink to fit; fonts stop at `minScale`.
 */
export function chooseLayout(
  totalWidthMm: number,
  paper: PaperSize,
  marginMm: number,
  requested: Orientation | 'auto',
  minScale: number,
): LayoutChoice {
  const fitFor = (o: Orientation) => Math.min(1, pageGeometry(paper, o, marginMm).printableWidthMm / Math.max(1, totalWidthMm));
  const orientation: Orientation =
    requested === 'auto' ? (fitFor('portrait') >= 0.75 ? 'portrait' : 'landscape') : requested;
  const colScale = fitFor(orientation);
  const floor = Math.min(1, Math.max(0.1, minScale));
  return { orientation, colScale, fontScale: Math.max(floor, colScale), squeezed: colScale < floor };
}

function charWidthEm(codePoint: number): number {
  if (codePoint === 0x20 || codePoint === 0xa0) return 0.3;
  const wide =
    (codePoint >= 0x1100 && codePoint <= 0x11ff) ||
    (codePoint >= 0x2e80 && codePoint <= 0xa4cf) ||
    (codePoint >= 0xac00 && codePoint <= 0xd7a3) ||
    (codePoint >= 0xf900 && codePoint <= 0xfaff) ||
    (codePoint >= 0xff00 && codePoint <= 0xff60) ||
    (codePoint >= 0xffe0 && codePoint <= 0xffe6) ||
    codePoint >= 0x1f000;
  if (wide) return 1;
  return codePoint < 0x80 ? 0.55 : 0.65;
}

/** Rough number of rendered lines for `text` in a column `widthMm` wide. */
export function estimateTextLines(text: string, widthMm: number, fontPt: number): number {
  const usable = Math.max(1, widthMm - CELL_PADDING_MM * 2);
  const emMm = fontPt * MM_PER_PT;
  let lines = 0;
  for (const segment of text.split(/\r\n|\r|\n/)) {
    let em = 0;
    for (const ch of segment) em += charWidthEm(ch.codePointAt(0) ?? 0);
    lines += Math.max(1, Math.ceil((em * emMm * 1.08) / usable));
  }
  return lines;
}

/** Height of a table row: tallest cell (wrapped text) but never below `minHeightMm`. */
export function estimateRowHeightMm(
  texts: readonly string[],
  colWidthsMm: readonly number[],
  fontPt: number,
  minHeightMm: number,
): number {
  let lines = 1;
  texts.forEach((text, i) => {
    if (text === '') return;
    lines = Math.max(lines, estimateTextLines(text, colWidthsMm[i] ?? 20, fontPt));
  });
  return Math.max(minHeightMm, lines * fontPt * MM_PER_PT * LINE_HEIGHT + CELL_PADDING_MM * 2);
}

export interface PrintPage {
  /** Inclusive index into the body rows. */
  startRow: number;
  endRow: number;
}

export interface PaginateOptions {
  /** Printable page height. */
  pageHeightMm: number;
  /** Height of the repeated header rows (drawn on every page). */
  headerHeightMm: number;
  /** Space taken above the table on the first page (title block). */
  firstPageExtraMm?: number;
}

/**
 * Splits body rows into pages. Rows never split across pages; a row taller than a page gets a
 * page of its own. Always returns at least one page when there is at least one row.
 */
export function paginateRows(rowHeightsMm: readonly number[], opts: PaginateOptions): PrintPage[] {
  const pages: PrintPage[] = [];
  let start = 0;
  let used = opts.headerHeightMm + (opts.firstPageExtraMm ?? 0);
  rowHeightsMm.forEach((height, i) => {
    const overflow = used + height > opts.pageHeightMm && i > start;
    if (overflow) {
      pages.push({ startRow: start, endRow: i - 1 });
      start = i;
      used = opts.headerHeightMm;
    }
    used += height;
  });
  if (rowHeightsMm.length > 0) pages.push({ startRow: start, endRow: rowHeightsMm.length - 1 });
  return pages;
}

export function pageCssFor(geometry: PageGeometry, marginMm: number): string {
  return `@page { size: ${round(geometry.pageWidthMm)}mm ${round(geometry.pageHeightMm)}mm; margin: ${round(marginMm)}mm; }`;
}

export function round(value: number, digits = 2): number {
  const factor = 10 ** digits;
  return Math.round(value * factor) / factor;
}
