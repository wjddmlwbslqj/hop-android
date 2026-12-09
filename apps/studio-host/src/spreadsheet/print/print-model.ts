import type { TableSnapshot } from '../transfer/types';
import { escapeHtml, renderRows, type CellRenderOptions } from './print-html';
import {
  MM_PER_PX,
  PAPER_A4,
  chooseLayout,
  estimateRowHeightMm,
  pageCssFor,
  pageGeometry,
  paginateRows,
  pxToMm,
  round,
  type LayoutChoice,
  type Orientation,
  type PageGeometry,
  type PrintPage,
} from './print-metrics';

export { escapeHtml } from './print-html';
export {
  PAPER_A4,
  PAPER_LETTER,
  chooseLayout,
  estimateRowHeightMm,
  estimateTextLines,
  pageGeometry,
  paginateRows,
  pxToMm,
  type LayoutChoice,
  type Orientation,
  type PageGeometry,
  type PaginateOptions,
  type PaperSize,
  type PrintPage,
} from './print-metrics';

export interface SheetPrintOptions {
  title?: string;
  /** Portrait paper size in mm (default A4 210 x 297). */
  pageWidthMm?: number;
  pageHeightMm?: number;
  marginMm?: number;
  /** 'auto' picks portrait when the table fits at 75 % or better. */
  orientation?: Orientation | 'auto';
  /** Rows repeated at the top of every page: true = 1, a number = that many, false = none. */
  repeatHeader?: boolean | number;
  baseFontPt?: number;
  gridlines?: boolean;
  /** Fonts never shrink below this fraction (default 0.5); columns shrink further to fit. */
  minScale?: number;
  /** 'css' = one table, repeating <thead>; 'explicit' = one table per page with its own header. */
  pagination?: 'css' | 'explicit';
  /** Rows beyond this many cells are cut and reported (default 150 000). */
  maxCells?: number;
}

export interface SheetPrintPlan {
  geometry: PageGeometry;
  layout: LayoutChoice;
  colWidthsMm: number[];
  rowHeightsMm: number[];
  headerRows: number;
  /** Body-row pages (indexes are relative to the first body row). */
  pages: PrintPage[];
  pageCount: number;
  pageCss: string;
  fontPt: number;
  /** Rows cut by `maxCells`. */
  droppedRows: number;
}

export interface SheetPrintDocument {
  html: string;
  pageCss: string;
  pageCount: number;
  orientation: Orientation;
  /** Effective font scale (1 = 100 %). */
  scale: number;
  droppedRows: number;
}

const TITLE_BLOCK_MM = 10;
const DEFAULT_COL_PX = 96;

function headerRowCount(snapshot: TableSnapshot, repeat: boolean | number | undefined): number {
  const wanted = repeat === undefined || repeat === true ? 1 : repeat === false ? 0 : Math.max(0, Math.floor(repeat));
  return Math.min(wanted, Math.max(0, snapshot.rows - 1));
}

function limitRows(snapshot: TableSnapshot, maxCells: number): { rows: number; dropped: number } {
  const perRow = Math.max(1, snapshot.cols);
  const rows = Math.max(1, Math.min(snapshot.rows, Math.floor(maxCells / perRow)));
  return { rows, dropped: snapshot.rows - rows };
}

/** Print layout for a snapshot, or null when there is nothing to print. */
export function planSheetPrint(snapshot: TableSnapshot, opts: SheetPrintOptions = {}): SheetPrintPlan | null {
  if (snapshot.rows <= 0 || snapshot.cols <= 0) return null;
  const paper = { widthMm: opts.pageWidthMm ?? PAPER_A4.widthMm, heightMm: opts.pageHeightMm ?? PAPER_A4.heightMm };
  const marginMm = opts.marginMm ?? 12;
  const naturalMm = Array.from({ length: snapshot.cols }, (_, c) => pxToMm(snapshot.colWidthsPx?.[c] ?? DEFAULT_COL_PX));
  const totalMm = naturalMm.reduce((a, b) => a + b, 0);
  const layout = chooseLayout(totalMm, paper, marginMm, opts.orientation ?? 'auto', opts.minScale ?? 0.5);
  const geometry = pageGeometry(paper, layout.orientation, marginMm);
  const colWidthsMm = naturalMm.map((w) => round(w * layout.colScale));
  const fontPt = round((opts.baseFontPt ?? 10) * layout.fontScale);
  const { rows, dropped } = limitRows(snapshot, opts.maxCells ?? 150_000);
  const rowHeightsMm = Array.from({ length: rows }, (_, r) =>
    round(estimateRowHeightMm(
      snapshot.cells[r].map((cell) => cell.text),
      colWidthsMm,
      fontPt,
      (snapshot.rowHeightsPx?.[r] ?? 26) * MM_PER_PX * layout.fontScale * 0.8,
    )),
  );
  const headerRows = Math.min(headerRowCount(snapshot, opts.repeatHeader), rows - 1);
  const headerHeight = rowHeightsMm.slice(0, headerRows).reduce((a, b) => a + b, 0);
  const pages = paginateRows(rowHeightsMm.slice(headerRows), {
    pageHeightMm: geometry.printableHeightMm,
    headerHeightMm: headerHeight,
    firstPageExtraMm: opts.title ? TITLE_BLOCK_MM : 0,
  });
  return {
    geometry,
    layout,
    colWidthsMm,
    rowHeightsMm,
    headerRows,
    pages,
    pageCount: Math.max(1, pages.length),
    pageCss: pageCssFor(geometry, marginMm),
    fontPt,
    droppedRows: dropped,
  };
}

function tableHtml(snapshot: TableSnapshot, plan: SheetPrintPlan, body: PrintPage | null, render: CellRenderOptions): string {
  const merges = snapshot.merges ?? [];
  const common = { cells: snapshot.cells, rowHeightsMm: plan.rowHeightsMm, merges };
  const widthMm = round(plan.colWidthsMm.reduce((a, b) => a + b, 0));
  const cols = plan.colWidthsMm.map((w) => `<col style="width:${w}mm">`).join('');
  const head =
    plan.headerRows > 0
      ? `<thead style="display:table-header-group">${renderRows({ ...common, startRow: 0, endRow: plan.headerRows - 1, tag: 'th' }, render)}</thead>`
      : '';
  const start = body ? plan.headerRows + body.startRow : plan.headerRows;
  const end = body ? plan.headerRows + body.endRow : plan.rowHeightsMm.length - 1;
  const rows = end >= start ? renderRows({ ...common, startRow: start, endRow: end, tag: 'td' }, render) : '';
  const style = `border-collapse:collapse;table-layout:fixed;width:${widthMm}mm;-webkit-print-color-adjust:exact;print-color-adjust:exact`;
  return `<table style="${style}"><colgroup>${cols}</colgroup>${head}<tbody>${rows}</tbody></table>`;
}

function titleHtml(title: string | undefined, fontPt: number): string {
  if (!title) return '';
  return `<h1 style="margin:0 0 2mm;font-size:${round(fontPt * 1.4)}pt;font-weight:700">${escapeHtml(title)}</h1>`;
}

/**
 * Self-contained, fully inline-styled HTML (no <style>, no scripts) for the printed table.
 * Safe to assign to innerHTML: every text and style value is escaped or whitelisted.
 */
export function buildSheetPrintHtml(snapshot: TableSnapshot, opts: SheetPrintOptions = {}): string {
  return buildSheetPrintDocument(snapshot, opts)?.html ?? '';
}

export function buildSheetPrintDocument(snapshot: TableSnapshot, opts: SheetPrintOptions = {}): SheetPrintDocument | null {
  const plan = planSheetPrint(snapshot, opts);
  if (!plan) return null;
  const render: CellRenderOptions = { gridlines: opts.gridlines !== false, fontPt: plan.fontPt };
  const title = titleHtml(opts.title, plan.fontPt);
  let inner: string;
  if (opts.pagination === 'explicit') {
    inner = plan.pages
      .map((page, i) => {
        const last = i === plan.pages.length - 1;
        const brk = last ? '' : ' style="break-after:page;page-break-after:always"';
        return `<div data-print-page="${i + 1}"${brk}>${i === 0 ? title : ''}${tableHtml(snapshot, plan, page, render)}</div>`;
      })
      .join('');
  } else {
    inner = `${title}${tableHtml(snapshot, plan, null, render)}`;
  }
  return {
    html: `<section class="hop-print-sheet">${inner}</section>`,
    pageCss: plan.pageCss,
    pageCount: plan.pageCount,
    orientation: plan.layout.orientation,
    scale: round(plan.layout.fontScale),
    droppedRows: plan.droppedRows,
  };
}
