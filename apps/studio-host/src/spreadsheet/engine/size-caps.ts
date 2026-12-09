/**
 * Every size cap of the spreadsheet workspace in one place. A limit is changed here or nowhere, so
 * a picker never offers a size the importer or the writer rejects (and the reverse).
 *
 * Nothing below drops data silently: where a cap applies, the caller either refuses with a message
 * or reports what was left out (see `grid-overflow.ts`, `print/sheet-print-job.ts`).
 */

/** Format limits of the sheet itself (`.xlsx`: 1,048,576 rows x 16,384 columns). */
export const SHEET_MAX_ROWS = 1_048_576;
export const SHEET_MAX_COLS = 16_384;

/**
 * Rows / columns the grid lets the user reach (scroll, select, type). The grid is virtualized, but
 * it still adds up row heights / column widths to place a row or a column (`rowTop`, `colLeft`,
 * `totalHeight` in `ui/sheet-grid.ts`), so the cost of one repaint grows with how deep it is and
 * with the cap. Measured (headless Chromium, 1280x800, synchronous render of one scroll step):
 *
 *   rows cap   | top   | 5k rows | 20k rows | 50k rows | last row
 *   20,000     | 3.5ms | 6.6ms   | 16 ms    | -        | 16 ms
 *   100,000    | 5.7ms | 9 ms    | 19 ms    | 41 ms    | 75 ms
 *   1,048,576  | 24 ms | 27 ms   | 37 ms    | 64 ms    | 770 ms
 *
 * and with the CPU throttled 4x (phone class) the 20,000-row cap costs 20 ms at row 5,000 and
 * about 50 ms at the very last row. Columns cost 5 ms at ZZ (702), 11 ms at 2,000 and 45-65 ms at
 * the format limit. So the caps are 20,000 rows (40x the former 500) and 702 columns (A..ZZ,
 * 13x the former 52): about one frame at the bottom of the grid on a desktop. A prefix-sum cache in
 * the grid would lift both to the format limits; until then cells beyond a cap are kept in the
 * workbook, saved and printed (print covers the whole used range), and the status bar says that
 * they are not shown (`grid-overflow.ts`).
 */
export const GRID_MAX_ROWS = 20_000;
export const GRID_MAX_COLS = 702;

/** A formula range up to this many cells is materialized exactly. */
export const RANGE_EXACT_CELLS = 250_000;
/** Beyond it the range is cut to the sheet's used area; if even that is larger, the formula is #VALUE!. */
export const RANGE_MAX_CELLS = 2_000_000;

/** Default size of a table handed to a document or slide when the caller names no limit (rows x columns). */
export const TRANSFER_MAX_ROWS = 200;
export const TRANSFER_MAX_COLS = 50;

/** Largest table the slide table builder / the sheet->slide import carries (rows x columns). */
export const SLIDE_TABLE_MAX_ROWS = 14;
export const SLIDE_TABLE_MAX_COLS = 8;

/** Default size limits of the small side-sheet editor (table builder). */
export const SIDE_EDITOR_MAX_ROWS = 30;
export const SIDE_EDITOR_MAX_COLS = 15;

/** Print / PDF: cells beyond this many are left out and the user is told how many rows that is. */
export const PRINT_MAX_CELLS = 150_000;
