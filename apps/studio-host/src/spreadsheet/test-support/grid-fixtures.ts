import { recalculateWorkbook } from '../engine/calc-engine';
import type { RangeCoord } from '../engine/cell-ref';
import { parseUserInput } from '../engine/number-format';
import type { GridAccessor } from '../engine/ranges';
import {
  cellKey,
  createEmptySheet,
  createWorkbook,
  type CellStyle,
  type Workbook,
  type Worksheet,
} from '../engine/workbook-model';

/** Test-only helpers. Not imported by product code. */

export interface FakeGridOptions {
  merges?: RangeCoord[];
  hiddenRows?: number[];
  hiddenCols?: number[];
}

/**
 * Builds a fake {@link GridAccessor} from an ASCII picture: '#' content, '.' empty,
 * 'n' numeric content. Rows may have different lengths.
 */
export function gridFromAscii(rows: string[], opts: FakeGridOptions = {}): GridAccessor {
  let bounds: RangeCoord | null = null;
  rows.forEach((line, r) => {
    [...line].forEach((ch, c) => {
      if (ch === '.' || ch === ' ') return;
      bounds = bounds
        ? {
            startRow: Math.min(bounds.startRow, r),
            startCol: Math.min(bounds.startCol, c),
            endRow: Math.max(bounds.endRow, r),
            endCol: Math.max(bounds.endCol, c),
          }
        : { startRow: r, startCol: c, endRow: r, endCol: c };
    });
  });
  const ch = (r: number, c: number) => rows[r]?.[c] ?? '.';
  return {
    usedBounds: bounds,
    merges: opts.merges ?? [],
    hasContent: (r, c) => ch(r, c) !== '.' && ch(r, c) !== ' ',
    isRowHidden: (r) => (opts.hiddenRows ?? []).includes(r),
    isColHidden: (c) => (opts.hiddenCols ?? []).includes(c),
    textAt: (r, c) => (ch(r, c) === '.' ? '' : `T${r}${c}`),
    isNumericAt: (r, c) => ch(r, c) === 'n',
  };
}

export type FixtureCell = string | number | null | { raw: string; style?: CellStyle };

/** Builds a real worksheet; values are parsed like user input and formulas stay raw. */
export function sheetFromRows(rows: FixtureCell[][], name = 'Sheet1', rowOffset = 0, colOffset = 0): Worksheet {
  const sheet = createEmptySheet(name, `sheet-${name}`);
  rows.forEach((line, r) => {
    line.forEach((entry, c) => {
      if (entry === null) return;
      const raw = typeof entry === 'object' ? entry.raw : String(entry);
      const style = typeof entry === 'object' ? entry.style : undefined;
      sheet.cells[cellKey(r + rowOffset, c + colOffset)] = {
        raw,
        value: raw.startsWith('=') ? null : parseUserInput(raw).value,
        ...(style ? { style } : {}),
      };
    });
  });
  return sheet;
}

export function workbookOf(...sheets: Worksheet[]): Workbook {
  const wb = createWorkbook('Test.xlsx', sheets);
  recalculateWorkbook(wb);
  return wb;
}
