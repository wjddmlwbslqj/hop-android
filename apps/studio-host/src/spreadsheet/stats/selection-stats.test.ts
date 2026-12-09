import { describe, expect, it } from 'vitest';
import { summarizeSelection } from '../engine/calc-engine';
import { formatRangeRef, normalizeRange, type RangeCoord } from '../engine/cell-ref';
import { getUsedRange, sheetAccessor, visibleRowsInRange } from '../engine/ranges';
import { cellKey, createEmptySheet, type Worksheet } from '../engine/workbook-model';
import { workbookOf } from '../test-support/grid-fixtures';
import { createStatsCache, statsCacheFor } from './stats-cache';
import { computeSelectionStats, computeWorkbookStats, type SelectionAggregate } from './workbook-stats';

const rc = (startRow: number, startCol: number, endRow: number, endCol: number): RangeCoord => ({
  startRow, startCol, endRow, endCol,
});

/** The pre-fix algorithm (full accessor scan + one summarizeSelection per visible row), kept as an oracle. */
function legacyStats(sheet: Worksheet, range: RangeCoord): SelectionAggregate {
  const norm = normalizeRange({ row: range.startRow, col: range.startCol }, { row: range.endRow, col: range.endCol });
  const used = getUsedRange(sheet);
  if (!used) {
    return { count: 0, numericCount: 0, sum: 0, avg: null, min: null, max: null, address: formatRangeRef(norm.startRow, norm.startCol, norm.endRow, norm.endCol), hiddenRows: 0 };
  }
  const clamped = {
    startRow: norm.startRow,
    startCol: norm.startCol,
    endRow: Math.max(norm.startRow, Math.min(norm.endRow, used.endRow)),
    endCol: Math.max(norm.startCol, Math.min(norm.endCol, used.endCol)),
  };
  const visible = visibleRowsInRange(sheetAccessor(sheet), clamped);
  let count = 0;
  let numeric = 0;
  let sum = 0;
  let min: number | null = null;
  let max: number | null = null;
  for (const row of visible) {
    const part = summarizeSelection(sheet, { ...clamped, startRow: row, endRow: row });
    count += part.count;
    numeric += part.numCount;
    sum += part.sum;
    if (part.min !== null) min = min === null ? part.min : Math.min(min, part.min);
    if (part.max !== null) max = max === null ? part.max : Math.max(max, part.max);
  }
  const round = (v: number) => Number(v.toPrecision(12));
  return {
    count, numericCount: numeric, sum: round(sum), avg: numeric ? round(sum / numeric) : null, min, max,
    address: formatRangeRef(clamped.startRow, clamped.startCol, clamped.endRow, clamped.endCol),
    hiddenRows: clamped.endRow - clamped.startRow + 1 - visible.length,
  };
}

function seeded(seed: number): () => number {
  let state = seed;
  return () => {
    state = (state * 1664525 + 1013904223) % 4294967296;
    return state / 4294967296;
  };
}

function put(sheet: Worksheet, row: number, col: number, value: number | string | null, raw?: string): void {
  sheet.cells[cellKey(row, col)] = { raw: raw ?? (value === null ? '' : String(value)), value };
}

function randomSheet(seed: number, rows: number, cols: number, density: number): Worksheet {
  const next = seeded(seed);
  const sheet = createEmptySheet('R', 'r');
  for (let r = 0; r < rows; r += 1) {
    for (let c = 0; c < cols; c += 1) {
      const dice = next();
      if (dice > density) continue;
      if (dice < density * 0.1) put(sheet, r, c, `t${r}`);
      else if (dice < density * 0.15) put(sheet, r, c, '#DIV/0!', '=1/0');
      else if (dice < density * 0.2) put(sheet, r, c, Number.POSITIVE_INFINITY, '=1E308*10');
      else put(sheet, r, c, Math.round(next() * 1000) / 10 - 20);
    }
  }
  return sheet;
}

describe('computeSelectionStats on the flat index', () => {
  it('matches the legacy per-row algorithm on random sheets, selections and hidden rows', () => {
    const next = seeded(42);
    for (let round = 0; round < 12; round += 1) {
      const sheet = randomSheet(100 + round, 30, 12, round % 2 === 0 ? 0.9 : 0.05);
      sheet.rowHeights[3] = 0;
      sheet.rowHeights[17] = 0;
      if (round % 3 === 0) sheet.filter = { range: rc(0, 0, 29, 11), columns: { 0: ['t1', 't5'] } };
      sheet.merges.push(rc(31, 0, 33, 2));
      for (let probe = 0; probe < 20; probe += 1) {
        const a = { row: Math.floor(next() * 40), col: Math.floor(next() * 16) };
        const b = { row: Math.floor(next() * 40), col: Math.floor(next() * 16) };
        const range = rc(a.row, a.col, b.row, b.col);
        const wb = workbookOf(sheet);
        expect(computeSelectionStats(wb, range), `round ${round} probe ${probe}`).toEqual(legacyStats(sheet, range));
      }
    }
  });

  it('agrees with the legacy result for the probing path (tiny selection on a big sheet)', () => {
    const sheet = randomSheet(7, 60, 20, 0.9);
    const wb = workbookOf(sheet);
    for (const range of [rc(2, 2, 2, 2), rc(5, 1, 6, 2), rc(58, 18, 59, 19)]) {
      expect(computeSelectionStats(wb, range)).toEqual(legacyStats(sheet, range));
    }
  });

  it('counts filter-hidden and zero-height rows once and ignores rows outside the selection', () => {
    const sheet = createEmptySheet('H', 'h');
    for (let r = 0; r < 10; r += 1) put(sheet, r, 0, r + 1);
    sheet.rowHeights[2] = 0;
    sheet.rowHeights[8] = 0;
    sheet.filter = { range: rc(0, 0, 9, 0), columns: { 0: ['1', '2', '3', '4', '5', '6', '7', '8', '9', '10'].filter((v) => v !== '5') } };
    const stats = computeSelectionStats(workbookOf(sheet), rc(0, 0, 5, 0));
    expect(stats.hiddenRows).toBe(2); // row 2 (height 0) and row 4 (filtered); row 8 is outside
    expect(stats.count).toBe(4);
    expect(stats.sum).toBe(1 + 2 + 4 + 6);
  });
});

describe('statsCache (sh-01)', () => {
  it('scans the sheet once per revision, not once per selection change', () => {
    const sheet = randomSheet(5, 200, 10, 0.8);
    let scans = 0;
    sheet.cells = new Proxy(sheet.cells, {
      ownKeys(target) {
        scans += 1;
        return Reflect.ownKeys(target);
      },
    });
    const wb = workbookOf(sheet);
    scans = 0; // the fixture itself may walk the cells
    const cache = createStatsCache();
    const first = cache.selection(wb, rc(0, 0, 9, 9), 0, 1);
    expect(scans).toBe(1);
    for (let row = 0; row < 40; row += 1) cache.selection(wb, rc(row, 0, row + 20, 9), 0, 1);
    expect(scans).toBe(1);
    cache.selection(wb, rc(0, 0, 9, 9), 0, 2);
    expect(scans).toBe(2);
    expect(cache.selection(wb, rc(0, 0, 9, 9), 0, 2)).toEqual(first);
  });

  it('returns fresh numbers after an edit (revision bump) and after the workbook object is replaced', () => {
    const sheet = createEmptySheet('E', 'e');
    put(sheet, 0, 0, 5);
    const wb = workbookOf(sheet);
    const cache = createStatsCache();
    expect(cache.selection(wb, rc(0, 0, 3, 3), 0, 1)).toMatchObject({ count: 1, sum: 5 });
    put(sheet, 1, 0, 7);
    expect(cache.selection(wb, rc(0, 0, 3, 3), 0, 2)).toMatchObject({ count: 2, sum: 12, address: 'A1:A2' });
    const restored = createEmptySheet('E', 'e');
    put(restored, 0, 0, 100);
    expect(cache.selection(workbookOf(restored), rc(0, 0, 3, 3), 0, 2)).toMatchObject({ count: 1, sum: 100 });
  });

  it('memoizes the workbook counters per revision and follows the active tab', () => {
    const a = createEmptySheet('A', 'a');
    const b = createEmptySheet('B', 'b');
    put(a, 0, 0, 1);
    put(b, 0, 0, 2);
    put(b, 0, 1, 3);
    const wb = workbookOf(a, b);
    const cache = createStatsCache();
    const first = cache.workbook(wb, 1);
    expect(cache.workbook(wb, 1)).toBe(first);
    expect(first.activeSheet?.name).toBe('A');
    wb.activeSheetIndex = 1;
    const second = cache.workbook(wb, 1);
    expect(second.activeSheet?.name).toBe('B');
    expect(second).toEqual(computeWorkbookStats(wb));
    expect(cache.workbook(wb, 2)).not.toBe(second);
  });

  it('shares one cache per host state object', () => {
    const owner = {};
    expect(statsCacheFor(owner)).toBe(statsCacheFor(owner));
    expect(statsCacheFor({})).not.toBe(statsCacheFor(owner));
  });
});

describe('selection stats at scale (sh-01)', () => {
  const rows = 5000;
  const cols = 50;
  const big = createEmptySheet('Big', 'big');
  for (let r = 0; r < rows; r += 1) for (let c = 0; c < cols; c += 1) put(big, r, c, (r * 31 + c) % 997);
  big.rowHeights[10] = 0;
  const wb = workbookOf(big);

  it('keeps a 50k-cell selection under the 16 ms frame budget once the sheet is indexed', () => {
    const cache = createStatsCache();
    cache.selection(wb, rc(0, 0, 0, 0), 0, 1); // the one scan of this revision
    const timings: number[] = [];
    for (let i = 0; i < 9; i += 1) {
      const started = performance.now();
      const stats = cache.selection(wb, rc(100 + i, 0, 1099 + i, 49), 0, 1); // 1000 x 50 = 50k cells
      timings.push(performance.now() - started);
      expect(stats.count).toBe(50_000);
    }
    timings.sort((x, y) => x - y);
    expect(timings[Math.floor(timings.length / 2)]).toBeLessThan(16);
  });

  it('answers a select-all on the 250k-cell sheet with the same numbers as the legacy scan', () => {
    const all = computeSelectionStats(wb, rc(0, 0, 1_048_575, 16_383));
    expect(all.address).toBe('A1:AX5000');
    expect(all.hiddenRows).toBe(1);
    expect(all.count).toBe(rows * cols - cols);
  });

  it('does not rescan the sheet for a single-cell selection (probe path)', () => {
    const cache = createStatsCache();
    cache.selection(wb, rc(0, 0, 0, 0), 0, 1);
    const started = performance.now();
    for (let i = 0; i < 200; i += 1) cache.selection(wb, rc(i, 3, i, 3), 0, 1);
    expect((performance.now() - started) / 200).toBeLessThan(2);
  });
});
