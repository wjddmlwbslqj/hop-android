import { describe, expect, it } from 'vitest';
import { CHART_KINDS, type ChartSpec } from '../../charts/chart-spec';
import type { TableSnapshot } from '../../spreadsheet/transfer/types';
import { applyElementPatch } from './slide-edit-ops';
import {
  addCounts,
  chartBox,
  chartElementFromSpec,
  chartPatch,
  chartSpecFromElement,
  chartSpecFromTransfer,
  contentBox,
  createImportDeck,
  findElementInDeck,
  hasCounts,
  NO_COUNTS,
  snapshotFromLegacyTable,
  tableForSlide,
  tablePatch,
  themeChartPalette,
  updateTableForSlide,
} from './slide-sheet-link';
import { createBlankDeck, createTextElement, type TableElement } from './slide-model';
import { getSlideTheme } from './themes';

const DECK = { slideWidthPt: 960, slideHeightPt: 540, themeId: createBlankDeck('en').themeId };

function grid(rows: number, cols: number, text = (r: number, c: number) => `r${r}c${c}`): TableSnapshot {
  return {
    rows,
    cols,
    cells: Array.from({ length: rows }, (_a, r) => Array.from({ length: cols }, (_b, c) => ({ text: text(r, c) }))),
  };
}

function spec(kind: ChartSpec['kind'], extra: Partial<ChartSpec> = {}): ChartSpec {
  return {
    kind,
    title: 'Sales',
    categories: ['Q1', 'Q2', 'Q3'],
    series: [
      { name: 'Target', values: [1, 2, 3] },
      { name: 'Actual', values: [3, 2, 1] },
    ],
    legend: true,
    ...extra,
  };
}

describe('placement boxes', () => {
  it('keeps the content area inside the slide below the title', () => {
    const box = contentBox({ widthPt: 960, heightPt: 540 });
    expect(box.x).toBeGreaterThan(0);
    expect(box.y).toBeGreaterThanOrEqual(100);
    expect(box.x + box.w).toBeLessThanOrEqual(960);
    expect(box.y + box.h).toBeLessThanOrEqual(540);
  });

  it('centres a capped chart box and survives a tiny slide', () => {
    const big = chartBox({ widthPt: 1920, heightPt: 1080 });
    expect(big.w).toBeLessThanOrEqual(700);
    expect(big.h).toBeLessThanOrEqual(400);
    expect(big.x * 2 + big.w).toBeCloseTo(1920, -1);
    const tiny = chartBox({ widthPt: 100, heightPt: 100 });
    expect(tiny.w).toBeGreaterThan(0);
    expect(tiny.h).toBeGreaterThan(0);
  });

  it('offers theme-matching series colours', () => {
    const theme = getSlideTheme(DECK.themeId);
    const palette = themeChartPalette(theme);
    expect(palette.slice(0, 3)).toEqual([theme.accent1, theme.accent2, theme.accent3]);
    expect(new Set(palette).size).toBe(palette.length);
  });
});

describe('tableForSlide', () => {
  it('fits a normal range inside the slide and reports nothing left out', () => {
    const result = tableForSlide(grid(4, 3), DECK, { name: 'Table' });
    const el = result.element;
    expect(el.name).toBe('Table');
    expect(el.rows).toHaveLength(4);
    expect(el.colWidths).toHaveLength(3);
    expect(el.x + el.w).toBeLessThanOrEqual(DECK.slideWidthPt);
    expect(el.y + el.h).toBeLessThanOrEqual(DECK.slideHeightPt);
    expect(result.truncated).toEqual(NO_COUNTS);
    expect(result.fits).toBe(true);
  });

  it('counts what the importer caps drop (rows, columns, long cells)', () => {
    const result = tableForSlide(grid(45, 20, (r, c) => (r === 1 && c === 1 ? 'x'.repeat(5000) : 'v')), DECK);
    expect(result.element.rows.length).toBe(30);
    expect(result.element.colWidths.length).toBe(15);
    expect(result.truncated).toEqual({ rows: 15, cols: 5, cells: 1 });
    expect(Math.max(...result.element.rows.flatMap((r) => r.cells.map((c) => c.text.length)))).toBeLessThanOrEqual(1000);
  });

  it('keeps hostile text as plain text (RTL, Korean, markup, newlines)', () => {
    const texts = ['مرحبا', '한글 입력', '<img src=x onerror=alert(1)>', 'a\nb'];
    const result = tableForSlide(grid(2, 2, (r, c) => texts[r * 2 + c]), DECK);
    const flat = result.element.rows.flatMap((r) => r.cells.map((c) => c.text));
    expect(flat[0]).toBe('مرحبا');
    expect(flat[1]).toBe('한글 입력');
    expect(flat[2]).toBe('<img src=x onerror=alert(1)>');
    expect(flat[3]).toBe('a b');
  });
});

describe('updateTableForSlide', () => {
  function placed(): TableElement {
    const el = tableForSlide(grid(3, 3), DECK).element;
    return { ...el, x: 77, y: 140, rotation: 5, opacity: 0.8, zIndex: 9, animation: 'fadeIn', name: 'Mine' } as TableElement;
  }

  it('keeps identity, placement, animation and width while the content changes', () => {
    const el = placed();
    const result = updateTableForSlide(el, grid(5, 4), DECK);
    const next = result.element;
    expect(next.id).toBe(el.id);
    expect(next.name).toBe('Mine');
    expect([next.x, next.y, next.rotation, next.opacity, next.zIndex, next.animation]).toEqual([77, 140, 5, 0.8, 9, 'fadeIn']);
    expect(next.w).toBeCloseTo(el.w, 3);
    expect(next.rows).toHaveLength(5);
    expect(next.colWidths).toHaveLength(4);
    expect(next.colWidths.reduce((a, b) => a + b, 0)).toBeCloseTo(el.w, 3);
  });

  it('keeps existing row heights and gives added rows the average', () => {
    const el = placed();
    el.rows.forEach((r, i) => { r.height = 30 + i * 10; });
    const next = updateTableForSlide(el, grid(4, 3), DECK).element;
    expect(next.rows.slice(0, 3).map((r) => r.height)).toEqual([30, 40, 50]);
    expect(next.rows[3].height).toBeCloseTo(40, 3);
  });

  it('squeezes added rows to the bottom edge of the slide while they still fit', () => {
    const el = placed();
    const result = updateTableForSlide(el, grid(12, 3), DECK);
    expect(result.fits).toBe(true);
    expect(result.element.y + result.element.h).toBeLessThanOrEqual(DECK.slideHeightPt);
  });

  it('reports that a table with too many rows spills below the slide instead of hiding it', () => {
    const result = updateTableForSlide(placed(), grid(30, 3), DECK);
    expect(result.fits).toBe(false);
    expect(result.element.rows).toHaveLength(30);
  });

  it('applies as ONE in-place patch that leaves identity untouched', () => {
    const el = placed();
    const id = el.id;
    const next = updateTableForSlide(el, grid(2, 2, (r, c) => `n${r}${c}`), DECK).element;
    applyElementPatch(el, tablePatch(next));
    expect(el.id).toBe(id);
    expect(el.rows[1].cells[1].text).toBe('n11');
    expect([el.x, el.y, el.rotation, el.zIndex, el.animation, el.name]).toEqual([77, 140, 5, 9, 'fadeIn', 'Mine']);
    expect(Object.keys(tablePatch(next)).sort()).toEqual(expect.arrayContaining(['colWidths', 'h', 'rows', 'w']));
    expect(Object.keys(tablePatch(next))).not.toContain('x');
    expect(Object.keys(tablePatch(next))).not.toContain('id');
  });
});

describe('charts', () => {
  it.each(CHART_KINDS)('maps %s exactly and keeps the data', (kind) => {
    const el = chartElementFromSpec(spec(kind), DECK, { lang: 'en' });
    expect(el.kind).toBe('chart');
    expect(el.chartType).toBe(kind);
    expect(el.categories).toEqual(['Q1', 'Q2', 'Q3']);
    expect(el.series.map((s) => s.values)).toEqual([[1, 2, 3], [3, 2, 1]]);
    expect(el.showLegend).toBe(true);
    expect(chartSpecFromElement(el).kind).toBe(kind);
  });

  it('places a new chart inside the slide and honours an id / name / box override', () => {
    const el = chartElementFromSpec(spec('column'), DECK, { lang: 'en', id: 'c-1', name: 'Chart', box: { x: 10, y: 20 } });
    expect(el.id).toBe('c-1');
    expect(el.name).toBe('Chart');
    expect([el.x, el.y]).toEqual([10, 20]);
    expect(el.x + el.w).toBeLessThanOrEqual(DECK.slideWidthPt);
  });

  it('patches only data fields so geometry, rotation, animation and z-order survive an edit', () => {
    const el = chartElementFromSpec(spec('column'), DECK, { lang: 'en', id: 'c-2' });
    Object.assign(el, { x: 33, y: 44, w: 300, h: 200, rotation: 12, zIndex: 7, animation: 'zoomIn' });
    const patch = chartPatch(spec('doughnut', { title: 'Changed', categories: ['A'], series: [{ name: 'S', values: [5] }], legend: false }));
    expect(Object.keys(patch).sort()).toEqual(['categories', 'chartType', 'series', 'showLegend', 'title']);
    applyElementPatch(el, patch);
    expect(el.id).toBe('c-2');
    expect(el.chartType).toBe('doughnut');
    expect(el.title).toBe('Changed');
    expect(el.showLegend).toBe(false);
    expect([el.x, el.y, el.w, el.h, el.rotation, el.zIndex, el.animation]).toEqual([33, 44, 300, 200, 12, 7, 'zoomIn']);
  });

  it('takes the legend flag of a hub transfer (showLegend) and of a spec (legend)', () => {
    expect(chartSpecFromTransfer({ ...spec('line'), legend: undefined, showLegend: false }).legend).toBe(false);
    expect(chartSpecFromTransfer({ ...spec('line'), legend: false, showLegend: true }).legend).toBe(true);
    expect(chartSpecFromTransfer(spec('line', { legend: false })).legend).toBe(false);
    expect(chartSpecFromTransfer({ ...spec('line'), showLegend: true })).not.toHaveProperty('showLegend');
  });

  it('normalises hostile transfers: NaN, Infinity, huge series counts, unsafe colours', () => {
    const hostile = spec('column', {
      categories: Array.from({ length: 500 }, (_v, i) => `c${i}`),
      series: Array.from({ length: 60 }, (_v, i) => ({
        name: `s${i}`,
        values: [Number.NaN, Number.POSITIVE_INFINITY, 4],
        color: 'url(javascript:alert(1))',
      })),
    });
    const clean = chartSpecFromTransfer(hostile);
    expect(clean.categories.length).toBeLessThanOrEqual(120);
    expect(clean.series.length).toBeLessThanOrEqual(24);
    expect(clean.series.every((s) => s.values.every(Number.isFinite))).toBe(true);
    expect(clean.series.every((s) => !String(s.color ?? '').includes('javascript'))).toBe(true);
  });
});

describe('snapshotFromLegacyTable', () => {
  it('uses headers as the first row and pads ragged rows', () => {
    const snap = snapshotFromLegacyTable({ headers: ['A', 'B', 'C'], rows: [['1'], ['2', '3', '4', '5']] });
    expect(snap.rows).toBe(3);
    expect(snap.cols).toBe(4);
    expect(snap.cells[0].map((c) => c.text)).toEqual(['A', 'B', 'C', '']);
    expect(snap.cells[1].map((c) => c.text)).toEqual(['1', '', '', '']);
    expect(snap.cells[2][3].text).toBe('5');
  });

  it('never produces a zero-column snapshot', () => {
    expect(snapshotFromLegacyTable({ headers: [], rows: [] }).cols).toBe(1);
  });
});

describe('counts', () => {
  it('adds finite non-negative integers and ignores junk', () => {
    expect(addCounts({ rows: 1, cols: 2, cells: 3 }, { rows: 2, cols: -5, cells: Number.NaN })).toEqual({ rows: 3, cols: 2, cells: 3 });
    expect(addCounts(NO_COUNTS, undefined)).toEqual(NO_COUNTS);
    expect(addCounts(NO_COUNTS, { rows: 2.9 })).toEqual({ rows: 2, cols: 0, cells: 0 });
  });

  it('knows when something was left out', () => {
    expect(hasCounts(NO_COUNTS)).toBe(false);
    expect(hasCounts({ rows: 0, cols: 0, cells: 1 })).toBe(true);
  });
});

describe('decks', () => {
  it('finds an element on any slide and answers null for a missing id', () => {
    const deck = createBlankDeck('en');
    deck.slides = [deck.slides[0], { ...deck.slides[0], id: 'second', elements: [createTextElement({ id: 'needle' })] }];
    const found = findElementInDeck(deck, 'needle');
    expect(found?.slideId).toBe('second');
    expect(found?.slideIndex).toBe(1);
    expect(findElementInDeck(deck, 'nope')).toBeNull();
  });

  it('creates a one-slide import deck in either language', () => {
    for (const lang of ['ko', 'en'] as const) {
      const deck = createImportDeck(lang);
      expect(deck.slides).toHaveLength(1);
      expect(deck.activeSlideIndex).toBe(0);
      expect(deck.slides[0].elements.length).toBeLessThanOrEqual(1);
    }
  });
});
