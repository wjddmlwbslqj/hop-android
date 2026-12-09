import { describe, expect, it } from 'vitest';
import type { RangeCoord } from './cell-ref';
import {
  detectCurrentRegion,
  detectCurrentRegionAt,
  detectCurrentRegionDetailed,
  expandToRegion,
  expandToRegionDetailed,
  getUsedRange,
  isCellNonEmpty,
  isSingleCell,
  limitRange,
  sheetAccessor,
  trimTitleRows,
  visibleColsInRange,
  visibleRowsInRange,
} from './ranges';
import { createSampleWorkbook } from './sample-workbooks';
import { cellKey, createEmptySheet } from './workbook-model';
import { gridFromAscii, sheetFromRows } from '../test-support/grid-fixtures';

const rc = (startRow: number, startCol: number, endRow: number, endCol: number): RangeCoord => ({
  startRow,
  startCol,
  endRow,
  endCol,
});

describe('detectCurrentRegion (Excel Ctrl+A semantics)', () => {
  it('returns null for an empty grid and for an empty cell with no populated neighbour', () => {
    expect(detectCurrentRegion(gridFromAscii([]), 0, 0)).toBeNull();
    expect(detectCurrentRegion(gridFromAscii(['....', '....']), 1, 1)).toBeNull();
    expect(detectCurrentRegion(gridFromAscii(['#....', '.....', '.....', '....#']), 2, 2)).toBeNull();
  });

  it('expands a contiguous block from any member cell', () => {
    const g = gridFromAscii(['...', '.##.', '.##.', '...']);
    for (const [r, c] of [[1, 1], [1, 2], [2, 1], [2, 2]]) {
      expect(detectCurrentRegion(g, r, c)).toEqual(rc(1, 1, 2, 2));
    }
  });

  it.each([
    ['blank row terminates', ['##', '##', '..', '##'], 0, 0, rc(0, 0, 1, 1)],
    ['blank row terminates (lower block)', ['##', '##', '..', '##'], 3, 1, rc(3, 0, 3, 1)],
    ['blank column terminates', ['##.##', '##.##'], 0, 0, rc(0, 0, 1, 1)],
    ['diagonal contact stays connected', ['#..', '.#.', '..#'], 0, 0, rc(0, 0, 2, 2)],
    ['region touching row 0 and col 0', ['###', '#.#', '###'], 1, 1, rc(0, 0, 2, 2)],
    ['isolated cell', ['#.#'], 0, 0, rc(0, 0, 0, 0)],
    ['L shape includes its bounding box', ['#..', '#..', '###'], 2, 2, rc(0, 0, 2, 2)],
  ] as Array<[string, string[], number, number, RangeCoord]>)('%s', (_name, rows, r, c, expected) => {
    expect(detectCurrentRegion(gridFromAscii(rows), r, c)).toEqual(expected);
  });

  it('borrows the nearest populated neighbour for an empty seed, left side first', () => {
    const g = gridFromAscii(['##.##', '##.##', '.....']);
    // Seed (0,2) is blank: left neighbour wins over the right block.
    expect(detectCurrentRegion(g, 0, 2)).toEqual(rc(0, 0, 1, 1));
    // Seed below the right block borrows via the upper neighbour.
    expect(detectCurrentRegion(g, 2, 4)).toEqual(rc(0, 3, 1, 4));
    // Diagonal neighbour only.
    expect(detectCurrentRegion(gridFromAscii(['#..', '...', '...']), 1, 1)).toEqual(rc(0, 0, 0, 0));
  });

  it('keeps hidden rows and columns inside the region (they are data, not separators)', () => {
    const g = gridFromAscii(['###', '###', '###'], { hiddenRows: [1], hiddenCols: [2] });
    expect(detectCurrentRegion(g, 0, 0)).toEqual(rc(0, 0, 2, 2));
  });

  it('grows over merged cells: an occupied merge extends the region, an empty merge does not', () => {
    // Title merged across A1:E1, table below it only 3 columns wide.
    const g = gridFromAscii(['#....', '###..', '###..'], { merges: [rc(0, 0, 0, 4)] });
    expect(detectCurrentRegion(g, 2, 1)).toEqual(rc(0, 0, 2, 4));
    // A merge anchored in empty cells next to the table is ignored.
    const h = gridFromAscii(['##...', '##...'], { merges: [rc(0, 3, 1, 4)] });
    expect(detectCurrentRegion(h, 0, 0)).toEqual(rc(0, 0, 1, 1));
  });

  it('accepts a cell object for the active cell', () => {
    const g = gridFromAscii(['##', '##']);
    expect(detectCurrentRegionAt(g, { row: 1, col: 1 })).toEqual(rc(0, 0, 1, 1));
    expect(detectCurrentRegionAt(g, { row: 9, col: 9 })).toBeNull();
  });

  it('seeds from a covered merge cell', () => {
    const g = gridFromAscii(['#..', '...', '...'], { merges: [rc(0, 0, 2, 2)] });
    expect(detectCurrentRegion(g, 2, 2)).toEqual(rc(0, 0, 2, 2));
  });

  it('reports a capped region when the probe budget is exhausted on huge dense sheets', () => {
    const dense: ReturnType<typeof gridFromAscii> = {
      usedBounds: rc(0, 0, 4999, 4999),
      hasContent: () => true,
    };
    const capped = detectCurrentRegionDetailed(dense, 10, 10, { maxProbes: 500 });
    expect(capped?.capped).toBe(true);
    expect(capped?.range.endRow).toBeLessThan(4999);
    const full = detectCurrentRegionDetailed(gridFromAscii(['##', '##']), 0, 0);
    expect(full).toEqual({ range: rc(0, 0, 1, 1), capped: false });
  });

  it('handles a very sparse sheet without scanning the empty space', () => {
    const sheet = createEmptySheet('S', 's');
    sheet.cells[cellKey(0, 0)] = { raw: 'a', value: 'a' };
    sheet.cells[cellKey(900_000, 900)] = { raw: 'z', value: 'z' };
    const started = Date.now();
    expect(detectCurrentRegion(sheet, 0, 0)).toEqual(rc(0, 0, 0, 0));
    expect(detectCurrentRegion(sheet, 900_000, 900)).toEqual(rc(900_000, 900, 900_000, 900));
    expect(Date.now() - started).toBeLessThan(500);
  });
});

describe('getUsedRange / isSingleCell / expandToRegion', () => {
  it('computes the used range, ignoring style-only cells and growing over occupied merges', () => {
    const s = createEmptySheet('S', 's');
    expect(getUsedRange(s)).toBeNull();
    s.cells[cellKey(4, 4)] = { raw: '', value: null, style: { bg: '#fff' } };
    expect(getUsedRange(s)).toBeNull();
    s.cells[cellKey(2, 1)] = { raw: 'x', value: 'x' };
    s.cells[cellKey(5, 3)] = { raw: '1', value: 1 };
    expect(getUsedRange(s)).toEqual(rc(2, 1, 5, 3));
    s.merges.push(rc(2, 1, 2, 6));
    expect(getUsedRange(s)).toEqual(rc(2, 1, 5, 6));
  });

  it('isCellNonEmpty follows raw or computed value', () => {
    expect(isCellNonEmpty(undefined)).toBe(false);
    expect(isCellNonEmpty({ raw: '', value: null })).toBe(false);
    expect(isCellNonEmpty({ raw: '', value: '' })).toBe(false);
    expect(isCellNonEmpty({ raw: '=A1', value: null })).toBe(true);
    expect(isCellNonEmpty({ raw: '', value: 0 })).toBe(true);
  });

  it('isSingleCell is true for 1x1 and for exactly one merge rectangle', () => {
    expect(isSingleCell(rc(3, 3, 3, 3))).toBe(true);
    expect(isSingleCell(rc(3, 3, 3, 4))).toBe(false);
    expect(isSingleCell(rc(0, 0, 1, 2), [rc(0, 0, 1, 2)])).toBe(true);
    expect(isSingleCell(rc(0, 0, 1, 3), [rc(0, 0, 1, 2)])).toBe(false);
    expect(isSingleCell(rc(2, 2, 0, 0))).toBe(false);
  });

  it('keeps multi-cell selections untouched and expands single cells by kind', () => {
    const g = gridFromAscii(['##...', '##...', '.....', '...#.']);
    expect(expandToRegionDetailed(g, rc(1, 1, 3, 3))).toEqual({ range: rc(1, 1, 3, 3), kind: 'selection', capped: false });
    expect(expandToRegionDetailed(g, rc(0, 0, 0, 0))).toMatchObject({ range: rc(0, 0, 1, 1), kind: 'region' });
    // Far empty cell (no populated neighbour) falls back to the whole used range.
    expect(expandToRegionDetailed(g, rc(0, 4, 0, 4))).toMatchObject({ range: rc(0, 0, 3, 3), kind: 'used' });
    expect(expandToRegionDetailed(gridFromAscii([]), rc(5, 6, 5, 6))).toMatchObject({ range: rc(5, 6, 5, 6), kind: 'cell' });
    expect(expandToRegion(g, rc(1, 1, 1, 1))).toEqual(rc(0, 0, 1, 1));
  });

  it('normalizes reversed selections and treats one merged cell as a single cell', () => {
    const g = gridFromAscii(['###', '###'], { merges: [rc(0, 0, 0, 1)] });
    expect(expandToRegion(g, rc(1, 2, 0, 0))).toEqual(rc(0, 0, 1, 2));
    expect(expandToRegionDetailed(g, rc(0, 0, 0, 1)).kind).toBe('region');
  });
});

describe('real sample workbook (title row 0, header row 1)', () => {
  const wb = createSampleWorkbook('sales', 'ko');
  const sheet = wb.sheets[0];

  it('finds the whole table from a data cell and trims the title row', () => {
    const region = detectCurrentRegion(sheet, 3, 2);
    expect(region).toEqual(rc(0, 0, 7, 5));
    const trimmed = trimTitleRows(sheet, region!);
    expect(trimmed.range).toEqual(rc(1, 0, 7, 5));
    expect(trimmed.titles).toEqual(['분기별 제품 매출 현황']);
    expect(trimmed.droppedRows).toBe(1);
  });

  it('works from a blank cell touching the table and from the second sheet', () => {
    expect(expandToRegion(sheet, rc(8, 0, 8, 0))).toEqual(rc(0, 0, 7, 5));
    expect(expandToRegion(sheet, rc(2, 6, 2, 6))).toEqual(rc(0, 0, 7, 5));
    const second = wb.sheets[1];
    expect(expandToRegion(second, rc(1, 1, 1, 1))).toEqual(rc(0, 0, 2, 1));
    expect(trimTitleRows(second, rc(0, 0, 2, 1)).range).toEqual(rc(0, 0, 2, 1));
  });

  it('does not treat the english sample the same as a different table', () => {
    const en = createSampleWorkbook('sales', 'en').sheets[0];
    expect(trimTitleRows(en, expandToRegion(en, rc(4, 1, 4, 1))).titles).toEqual(['Q1-Q4 Product Sales Dashboard']);
  });
});

describe('trimTitleRows', () => {
  it.each([
    ['title above header', ['#...', '####', '####', '####'], rc(0, 0, 3, 3), rc(1, 0, 3, 3), 1],
    ['two stacked titles', ['#...', '#...', '####', '####', '####'], rc(0, 0, 4, 3), rc(2, 0, 4, 3), 2],
    ['no title when top row is filled', ['####', '####', '####'], rc(0, 0, 2, 3), rc(0, 0, 2, 3), 0],
    ['numeric next row means data, not a title (header with one label)', ['#..', 'nn.', 'nn.'], rc(0, 0, 2, 2), rc(0, 0, 2, 2), 0],
    ['never leaves fewer than two rows', ['#...', '####'], rc(0, 0, 1, 3), rc(0, 0, 1, 3), 0],
    ['single-column ranges are untouched', ['#', '#', '#'], rc(0, 0, 2, 0), rc(0, 0, 2, 0), 0],
    ['numeric single top cell is not a title', ['n...', '####', '####'], rc(0, 0, 2, 3), rc(0, 0, 2, 3), 0],
  ] as Array<[string, string[], RangeCoord, RangeCoord, number]>)('%s', (_n, rows, range, expected, dropped) => {
    const out = trimTitleRows(gridFromAscii(rows), range);
    expect(out.range).toEqual(expected);
    expect(out.droppedRows).toBe(dropped);
    expect(out.titles).toHaveLength(dropped);
  });

  it('accepts a merged title even when the next row already holds numbers', () => {
    const g = gridFromAscii(['#...', 'nnnn', 'nnnn'], { merges: [rc(0, 0, 0, 3)] });
    expect(trimTitleRows(g, rc(0, 0, 2, 3)).range).toEqual(rc(1, 0, 2, 3));
  });

  it('drops at most three title rows and reports their text', () => {
    const three = gridFromAscii(['#...', '#...', '#...', '####', '####']);
    const out = trimTitleRows(three, rc(0, 0, 4, 3));
    expect(out.range.startRow).toBe(3);
    expect(out.titles).toEqual(['T00', 'T10', 'T20']);
    // A taller single-cell block is more likely data than a title.
    const four = gridFromAscii(['#...', '#...', '#...', '#...', '####', '####']);
    expect(trimTitleRows(four, rc(0, 0, 5, 3)).droppedRows).toBe(0);
  });
});

describe('limitRange and visibility helpers', () => {
  it('caps rows and cols and reports what was dropped', () => {
    expect(limitRange(rc(2, 3, 11, 12), 4, 5)).toEqual({ range: rc(2, 3, 5, 7), droppedRows: 6, droppedCols: 5 });
    expect(limitRange(rc(0, 0, 1, 1), 10, 10)).toEqual({ range: rc(0, 0, 1, 1), droppedRows: 0, droppedCols: 0 });
    expect(limitRange(rc(0, 0, 5, 5), 0, 0).range).toEqual(rc(0, 0, 0, 0));
  });

  it('lists visible rows/cols excluding filter-hidden rows and zero-size rows/cols', () => {
    const s = sheetFromRows([['h', 'x'], ['a', 'x'], ['b', 'y'], ['c', 'x']]);
    s.filter = { range: rc(0, 0, 3, 1), columns: { 1: ['x'] } };
    s.rowHeights[3] = 0;
    s.colWidths[1] = 0;
    expect(visibleRowsInRange(s, rc(0, 0, 3, 1))).toEqual([0, 1]);
    expect(visibleColsInRange(s, rc(0, 0, 3, 1))).toEqual([0]);
    expect(sheetAccessor(s).isRowHidden?.(2)).toBe(true);
  });

  it('is fast on a dense 500 x 52 sheet', () => {
    const s = createEmptySheet('Dense', 'd');
    for (let r = 0; r < 500; r += 1) for (let c = 0; c < 52; c += 1) s.cells[cellKey(r, c)] = { raw: 'x', value: 'x' };
    const started = Date.now();
    expect(detectCurrentRegion(s, 250, 26)).toEqual(rc(0, 0, 499, 51));
    expect(Date.now() - started).toBeLessThan(1000);
  });
});
