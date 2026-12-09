import type { RangeCoord } from '../engine/cell-ref';

/**
 * Neutral table payload that leaves the spreadsheet: formatted display text plus the few visual
 * attributes slide/doc tables can carry. Colors are always '#rrggbb'.
 *
 * `src/host/workspace-transfer.ts` (shared with presentation code) aligns with this shape; the
 * optional fields are extras that print/speech/doc paths use and slide code may ignore.
 */
export interface TransferCell {
  text: string;
  bg?: string;
  color?: string;
  bold?: boolean;
  align?: 'left' | 'center' | 'right';
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
}

export interface TransferTruncation {
  /** Visible rows dropped by the row cap. */
  rows: number;
  /** Visible columns dropped by the column cap. */
  cols: number;
  /** Cells whose text was shortened by the per-cell character cap. */
  cells: number;
}

export interface TableSnapshot {
  rows: number;
  cols: number;
  cells: TransferCell[][];
  /** Sheet pixel width of each kept column (length = cols). */
  colWidthsPx?: number[];
  /** Sheet pixel height of each kept row (length = rows). */
  rowHeightsPx?: number[];
  /** 0-based sheet row of every snapshot row (hidden rows are skipped, so not contiguous). */
  sourceRows?: number[];
  /** 0-based sheet column of every snapshot column. */
  sourceCols?: number[];
  /** Merged areas in snapshot coordinates (hidden rows/cols already removed). */
  merges?: RangeCoord[];
  truncated?: TransferTruncation;
}

export interface TransferSelection {
  /** Defaults to the workbook's active sheet. */
  sheetIndex?: number;
  range: RangeCoord;
}

export interface SheetTransferTable {
  snapshot: TableSnapshot;
  sheetName: string;
  /** A1-style label of the source range, e.g. "A2:F8". */
  rangeLabel: string;
  /** The source range after expansion, title trimming and caps. */
  range: RangeCoord;
  /** Text of the first dropped title row, if any. */
  title?: string;
  titles: string[];
  /** True when a single cell was expanded to its surrounding table. */
  autoExpanded: boolean;
  /** First row looks like a header (text only, no numbers). */
  hasHeaderRow: boolean;
}
