import { shiftFormulaRefs, type RangeCoord } from '../engine/cell-ref';
import { setCellFromUserInput } from '../engine/cell-edit';
import { resolveDataRegion } from '../engine/data-region';
import { cellKey, getCell, GRID_MAX_COLS, GRID_MAX_ROWS, type CellStyle, type Worksheet } from '../engine/workbook-model';
import type { SheetHostContext } from './sheet-host-context';

export type FillDirection = 'down' | 'right';

export interface FillCell {
  row: number;
  col: number;
  raw: string;
  style?: CellStyle;
}

/**
 * Ctrl+D / Ctrl+R: the first row (column) of the selection is copied into the rest of it, formulas with
 * their relative references shifted (no series continuation, unlike the fill handle). A one-row (one-column)
 * selection copies from the row above (column to the left), as in the official apps.
 */
export function planFill(sheet: Worksheet, selection: RangeCoord, dir: FillDirection): FillCell[] {
  const range = { ...selection };
  if (dir === 'down' && range.startRow === range.endRow) range.startRow -= 1;
  if (dir === 'right' && range.startCol === range.endCol) range.startCol -= 1;
  if (range.startRow < 0 || range.startCol < 0) return [];
  const out: FillCell[] = [];
  for (let r = range.startRow; r <= range.endRow; r += 1) {
    for (let c = range.startCol; c <= range.endCol; c += 1) {
      const srcRow = dir === 'down' ? range.startRow : r;
      const srcCol = dir === 'right' ? range.startCol : c;
      if (srcRow === r && srcCol === c) continue;
      const src = getCell(sheet, srcRow, srcCol);
      const raw = src?.raw ?? '';
      out.push({
        row: r,
        col: c,
        raw: raw.startsWith('=') ? shiftFormulaRefs(raw, r - srcRow, c - srcCol) : raw,
        ...(src?.style ? { style: { ...src.style } } : {}),
      });
    }
  }
  return out;
}

/** Ctrl+A: the data region around the cursor first, the whole grid when that is already selected. */
export function planSelectAll(sheet: Worksheet, selection: RangeCoord): RangeCoord {
  const region = resolveDataRegion(sheet, selection);
  const same =
    region.startRow === selection.startRow && region.endRow === selection.endRow &&
    region.startCol === selection.startCol && region.endCol === selection.endCol;
  return same ? { startRow: 0, startCol: 0, endRow: GRID_MAX_ROWS - 1, endCol: GRID_MAX_COLS - 1 } : region;
}

export interface GridShortcuts {
  selectAll(): void;
  fill(dir: FillDirection): void;
}

export function createGridShortcuts(ctx: SheetHostContext): GridShortcuts {
  return {
    selectAll() {
      const range = planSelectAll(ctx.sheet(), ctx.currentRange());
      ctx.state.active = { row: range.startRow, col: range.startCol };
      ctx.state.anchor = { row: range.endRow, col: range.endCol };
      ctx.sync(false);
    },
    fill(dir) {
      const cells = planFill(ctx.sheet(), ctx.currentRange(), dir);
      if (cells.length === 0) return;
      ctx.commitHistory();
      const sheet = ctx.sheet();
      for (const cell of cells) {
        setCellFromUserInput(sheet, cell.row, cell.col, cell.raw);
        const key = cellKey(cell.row, cell.col);
        if (!cell.style && !sheet.cells[key]) continue;
        const target = sheet.cells[key] ?? { raw: '', value: null };
        if (cell.style) target.style = { ...cell.style };
        else delete target.style;
        sheet.cells[key] = target;
      }
      ctx.sync(false);
    },
  };
}
