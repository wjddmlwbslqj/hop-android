/**
 * Sheet snapshot <-> slide table (pure). Decision D1: a slide table receives the VISIBLE (formatted)
 * text of the sheet range as plain cell text, plus the few styles the slide table model has
 * (fill, text colour, bold, alignment). Formulas, italics, underline, font sizes and merged cells do not
 * persist: merged areas are flattened (the top-left text stays, the covered cells become empty and take
 * the same fill so the block still looks like one cell).
 *
 *   tableElementFromSnapshot(snapshot, opts)       -> new TableElement (also `...Detailed` with truncation info)
 *   updateTableElementFromSnapshot(el, snapshot)   -> the same table after editing it in the side sheet
 *                                                     (id, name, position, rotation, opacity, z-order, animation,
 *                                                     lock and border colour are kept; the width stays)
 *   snapshotFromTableElement(el)                   -> TableSnapshot to reopen a slide table in the side sheet
 *
 * Line breaks inside a cell become spaces (the slide table model and its PPTX writer keep one line per cell).
 *
 * Styling rules for imported cells: an explicit sheet background wins, otherwise the slide theme styles the
 * header row and the stripes; a text colour that would be unreadable on its fill is replaced by black/white;
 * alignment is the sheet's when set, else header centred, numbers right, other text left. Caps: 30 rows,
 * 15 columns, 1000 characters per cell (the number of dropped rows/columns/shortened cells is reported).
 */
import type { TableSnapshot, TransferCell } from '../../spreadsheet/transfer/types';
import { createTableElement, type SlideTableCell, type SlideTableRow, type TableElement, type TextAlign } from '../model/slide-model';
import { cleanText } from '../model/slide-text';
import { getSlideTheme, type SlideTheme } from '../model/themes';
import { ensureReadable, layoutTable, looksNumeric, normalizeHex, readableOn, type TableBox } from './table-import-layout';

export const MAX_IMPORT_ROWS = 30;
export const MAX_IMPORT_COLS = 15;
export const MAX_IMPORT_CELL_CHARS = 1000;
const DEFAULT_SLIDE = { widthPt: 960, heightPt: 540 };

export interface TableImportOptions {
  /** Target area in slide pt. Default: the content area of a "title + content" slide of `slide`. */
  box?: Partial<TableBox>;
  slide?: { widthPt: number; heightPt: number };
  theme?: SlideTheme;
  /** First snapshot row is a header row. Default: the snapshot has at least two rows. */
  headerRow?: boolean;
  stripedRows?: boolean;
  id?: string;
  /** Element name (a localized label from the caller). Default: the slide-model factory's default name. */
  name?: string;
  maxRows?: number;
  maxCols?: number;
  maxCellChars?: number;
  /** Horizontal placement inside the box when the table is narrower. Default 'center'. */
  align?: 'left' | 'center';
}

export interface TableImportResult {
  element: TableElement;
  truncated: { rows: number; cols: number; cells: number };
  /** False when the rows cannot be squeezed into the box height (rows keep a 22 pt minimum): the table spills below the box. */
  fits: boolean;
}

const clampInt = (n: number | undefined, lo: number, hi: number, dflt: number): number =>
  (n !== undefined && Number.isFinite(n) ? Math.max(lo, Math.min(hi, Math.trunc(n))) : dflt);

const count = (n: unknown): number => (typeof n === 'number' && Number.isFinite(n) ? Math.max(0, Math.trunc(n)) : 0);

function resolveBox(opts: TableImportOptions): TableBox {
  const slide = opts.slide ?? DEFAULT_SLIDE;
  const mx = Math.round(slide.widthPt * 0.075);
  const base = { x: mx, y: 120, w: slide.widthPt - mx * 2, h: slide.heightPt - 168 };
  const pick = (v: number | undefined, d: number): number => (v !== undefined && Number.isFinite(v) ? v : d);
  return { x: pick(opts.box?.x, base.x), y: pick(opts.box?.y, base.y), w: Math.max(1, pick(opts.box?.w, base.w)), h: Math.max(1, pick(opts.box?.h, base.h)) };
}

function shorten(text: string, max: number): { text: string; cut: boolean } {
  const chars = Array.from(text);
  return chars.length <= max ? { text, cut: false } : { text: `${chars.slice(0, Math.max(1, max - 1)).join('')}…`, cut: true };
}

interface Counters { cells: number }

function buildCell(src: TransferCell | undefined, ctx: { header: boolean; stripe: boolean; theme: SlideTheme; maxChars: number; counters: Counters }): SlideTableCell {
  const { header, stripe, theme } = ctx;
  const cut = shorten(cleanText(src?.text ?? '').replace(/\s*\n\s*/g, ' ').trim(), ctx.maxChars);
  if (cut.cut) ctx.counters.cells += 1;
  const bg = normalizeHex(src?.bg);
  const fill = bg ?? (header ? theme.tableHeaderBg : stripe ? theme.tableStripeBg : theme.surface);
  const wanted = normalizeHex(src?.color);
  const color = wanted ? ensureReadable(wanted, fill) : bg ? readableOn(bg) : header ? theme.tableHeaderText : theme.bodyColor;
  const align: TextAlign = src?.align ?? (header ? 'center' : looksNumeric(cut.text) ? 'right' : 'left');
  return { text: cut.text, fill, color, ...(header || src?.bold ? { bold: true } : {}), align };
}

function validMerges(snapshot: TableSnapshot, rows: number, cols: number): NonNullable<TableSnapshot['merges']> {
  const ok = (n: number): boolean => Number.isInteger(n) && n >= 0;
  return (snapshot.merges ?? []).filter((m) => m && ok(m.startRow) && ok(m.startCol) && ok(m.endRow) && ok(m.endCol)
    && m.startRow < rows && m.startCol < cols && (m.endRow > m.startRow || m.endCol > m.startCol));
}

/** Flattens merged areas: covered cells become empty and share the top-left fill. */
function flattenMerges(grid: SlideTableCell[][], snapshot: TableSnapshot, rows: number, cols: number): void {
  for (const m of validMerges(snapshot, rows, cols)) {
    const anchor = grid[m.startRow][m.startCol];
    for (let r = m.startRow; r <= Math.min(m.endRow, rows - 1); r += 1) {
      for (let c = m.startCol; c <= Math.min(m.endCol, cols - 1); c += 1) {
        if (r !== m.startRow || c !== m.startCol) grid[r][c] = { ...grid[r][c], text: '', fill: anchor.fill, color: anchor.color };
      }
    }
  }
}

function column<T>(values: readonly T[] | undefined, count: number): T[] | undefined {
  return values ? values.slice(0, count) : undefined;
}

function build(snapshot: TableSnapshot, opts: TableImportOptions, extra: { width: 'fill' | 'natural'; keep?: TableElement }): TableImportResult {
  const theme = opts.theme ?? getSlideTheme('clean');
  const cells = Array.isArray(snapshot.cells) ? snapshot.cells : [];
  const srcRows = Math.min(count(snapshot.rows), cells.length);
  const srcCols = Math.max(count(snapshot.cols), cells.reduce((m, r) => Math.max(m, Array.isArray(r) ? r.length : 0), 0));
  const rows = Math.max(1, Math.min(srcRows, clampInt(opts.maxRows, 1, 200, MAX_IMPORT_ROWS)));
  const cols = Math.max(1, Math.min(srcCols, clampInt(opts.maxCols, 1, 60, MAX_IMPORT_COLS)));
  const headerRow = (opts.headerRow ?? srcRows >= 2) && rows > 1;
  const striped = opts.stripedRows ?? true;
  const counters: Counters = { cells: 0 };
  const maxChars = clampInt(opts.maxCellChars, 8, 20000, MAX_IMPORT_CELL_CHARS);
  const grid = Array.from({ length: rows }, (_v, r) => Array.from({ length: cols }, (_w, c) => {
    const header = headerRow && r === 0;
    const bodyIndex = r - (headerRow ? 1 : 0);
    return buildCell(cells[r]?.[c], { header, stripe: striped && bodyIndex % 2 === 1, theme, maxChars, counters });
  }));
  flattenMerges(grid, snapshot, rows, cols);
  const box = resolveBox(opts);
  const layout = layoutTable({
    cols, rows, naturalColW: column(snapshot.colWidthsPx, cols), naturalRowH: column(snapshot.rowHeightsPx, rows),
    box, width: extra.width, align: opts.align ?? 'center',
  });
  const tableRows: SlideTableRow[] = grid.map((cells, r) => ({ height: layout.rowHeights[r], cells }));
  const base = createTableElement(grid.map((row) => row.map((c) => c.text)), theme, {
    id: opts.id, name: opts.name, x: layout.x, y: box.y, w: layout.w, h: layout.h,
    colWidths: layout.colWidths, headerRow, stripedRows: striped,
  });
  const element: TableElement = { ...base, rows: tableRows };
  return {
    element: extra.keep ? keepIdentity(element, extra.keep) : element,
    truncated: { rows: Math.max(0, srcRows - rows), cols: Math.max(0, srcCols - cols), cells: counters.cells },
    fits: layout.h <= box.h + 1,
  };
}

/** The new table body with the identity and placement of `old`. */
function keepIdentity(next: TableElement, old: TableElement): TableElement {
  return {
    ...next, id: old.id, name: old.name, x: old.x, y: old.y, rotation: old.rotation, opacity: old.opacity, zIndex: old.zIndex,
    animation: old.animation, borderColor: old.borderColor, ...(old.locked ? { locked: true } : {}),
  };
}

export function tableFromSnapshotDetailed(snapshot: TableSnapshot, opts: TableImportOptions = {}): TableImportResult {
  return build(snapshot, opts, { width: 'natural' });
}

/** A new slide table from a sheet range snapshot (see the module note for the rules). */
export function tableElementFromSnapshot(snapshot: TableSnapshot, opts: TableImportOptions = {}): TableElement {
  return build(snapshot, opts, { width: 'natural' }).element;
}

/**
 * Re-applies an edited snapshot to an existing slide table. The table keeps its identity, position and
 * width (columns are re-split to fit the old width), the header/stripe flags of the old table are kept
 * unless `opts` says otherwise, and heights follow the new content.
 */
export function updateTableElementFromSnapshot(el: TableElement, snapshot: TableSnapshot, opts: TableImportOptions = {}): TableImportResult {
  const merged: TableImportOptions = {
    headerRow: el.headerRow !== false, stripedRows: el.stripedRows !== false, align: 'left', ...opts,
    box: { x: el.x, y: el.y, w: el.w, h: Math.max(el.h, opts.box?.h ?? 0), ...opts.box },
  };
  const sizes = snapshot.colWidthsPx ?? (el.colWidths.length === snapshot.cols ? el.colWidths : undefined);
  return build({ ...snapshot, colWidthsPx: sizes ? [...sizes] : undefined }, merged, { width: 'fill', keep: el });
}

/** Plain-value snapshot of a slide table for the side sheet (text plus the cell styles the model has). */
export function snapshotFromTableElement(el: TableElement): TableSnapshot {
  const rows = el.rows.length;
  const cols = Math.max(0, ...el.rows.map((r) => r.cells.length), el.colWidths.length);
  const cells: TransferCell[][] = el.rows.map((row) => Array.from({ length: cols }, (_v, c) => {
    const cell = row.cells[c];
    const bg = normalizeHex(cell?.fill);
    const color = normalizeHex(cell?.color);
    return {
      text: cell?.text ?? '', ...(bg ? { bg } : {}), ...(color ? { color } : {}), ...(cell?.bold ? { bold: true } : {}), ...(cell?.align ? { align: cell.align } : {}),
    };
  }));
  return {
    rows, cols, cells,
    colWidthsPx: Array.from({ length: cols }, (_v, c) => Math.max(1, Math.round(el.colWidths[c] ?? 80))),
    rowHeightsPx: el.rows.map((r) => Math.max(1, Math.round(r.height ?? (rows > 0 ? el.h / rows : 36)))),
  };
}
