import { describe, expect, it, vi } from 'vitest';
import { setLocale } from '@/upstream/i18n';
import '../../hop-i18n';
import { CHART_KINDS, type ChartSpec } from '../../charts/chart-spec';
import type { SideSheetResult } from '../../spreadsheet/side-sheet';
import type { TableSnapshot } from '../../spreadsheet/transfer/types';
import { createBlankDeck, type ChartElement, type TableElement } from '../model/slide-model';
import { chartElementFromSpec, findElementInDeck, tableForSlide } from '../model/slide-sheet-link';
import { createSlideEdit } from './slide-host-edit';
import { createSlideHostState } from './slide-host-state';
import { createSheetApplier } from './slide-side-sheet-apply';

function grid(rows: number, cols: number, text = (r: number, c: number) => `${r}${c}`): TableSnapshot {
  return { rows, cols, cells: Array.from({ length: rows }, (_a, r) => Array.from({ length: cols }, (_b, c) => ({ text: text(r, c) }))) };
}
const chartSpec = (kind: ChartSpec['kind'] = 'column', extra: Partial<ChartSpec> = {}): ChartSpec => ({
  kind, title: 'Sales', categories: ['Q1', 'Q2'], series: [{ name: 'A', values: [1, 2] }], legend: true, ...extra,
});
const tableResult = (snapshot: TableSnapshot, headerRow = true): SideSheetResult => ({ kind: 'table', snapshot, headerRow });
const chartResult = (spec: ChartSpec): SideSheetResult => ({ kind: 'chart', spec, orientation: 'columns' });

function setup() {
  setLocale('en');
  const state = createSlideHostState(createBlankDeck('en'));
  const sync = vi.fn();
  const edit = createSlideEdit({ state, lang: () => 'en', sync } as never);
  const notify = vi.fn();
  const applier = createSheetApplier({ state, edit, lang: () => 'en', notify });
  const undoSteps = () => {
    let n = 0;
    while (state.undo() && n < 50) n += 1;
    return n;
  };
  return { state, edit, notify, applier, sync, undoSteps };
}

describe('createSheetApplier tables', () => {
  it('inserts a new table on the active slide as ONE undo step and selects it', () => {
    const { state, applier, notify, undoSteps } = setup();
    const before = state.getSlide().elements.length;
    expect(applier.applyTable(tableResult(grid(4, 3)), null)).toBe(true);
    const els = state.getSlide().elements;
    expect(els).toHaveLength(before + 1);
    expect(els[els.length - 1].kind).toBe('table');
    expect(state.getSelectedId()).toBe(els[els.length - 1].id);
    expect(notify).toHaveBeenCalledTimes(1);
    expect(undoSteps()).toBe(1);
    expect(state.getSlide().elements).toHaveLength(before);
  });

  it('updates the bound table in place: one undo step, identity and placement kept', () => {
    const { state, edit, applier, undoSteps } = setup();
    const created = tableForSlide(grid(3, 3), state.getDeck(), { name: 'Mine' }).element;
    Object.assign(created, { x: 70, y: 150, rotation: 4, animation: 'fadeIn' });
    edit.addElementTo(state.getSlide().id, created);
    const id = created.id;

    expect(applier.applyTable(tableResult(grid(2, 2, (r, c) => `n${r}${c}`)), id)).toBe(true);
    const found = findElementInDeck(state.getDeck(), id);
    const el = found?.element as TableElement;
    expect(el.id).toBe(id);
    expect(el.rows).toHaveLength(2);
    expect(el.rows[1].cells[1].text).toBe('n11');
    expect([el.name, el.x, el.y, el.rotation, el.animation]).toEqual(['Mine', 70, 150, 4, 'fadeIn']);
    expect(state.getSlide().elements.filter((e) => e.kind === 'table')).toHaveLength(1);
    // the insert and the apply are one undo step each
    expect(undoSteps()).toBe(2);
  });

  it('reads the bound element by id after undo replaced the deck', () => {
    const { state, edit, applier } = setup();
    const created = tableForSlide(grid(2, 2), state.getDeck()).element;
    edit.addElementTo(state.getSlide().id, created);
    const deckBefore = state.getDeck();
    edit.addElementTo(state.getSlide().id, tableForSlide(grid(2, 2), state.getDeck()).element);
    state.undo();
    expect(state.getDeck()).not.toBe(deckBefore);
    expect(applier.applyTable(tableResult(grid(3, 2)), created.id)).toBe(true);
    expect((findElementInDeck(state.getDeck(), created.id)?.element as TableElement).rows).toHaveLength(3);
  });

  it('falls back to inserting a NEW table (with its own message) when the target was deleted', () => {
    const { state, edit, applier, notify } = setup();
    const created = tableForSlide(grid(2, 2), state.getDeck()).element;
    edit.addElementTo(state.getSlide().id, created);
    edit.deleteElement(created.id);
    const before = state.getSlide().elements.length;
    expect(applier.applyTable(tableResult(grid(2, 2)), created.id)).toBe(true);
    expect(state.getSlide().elements).toHaveLength(before + 1);
    expect(findElementInDeck(state.getDeck(), created.id)).toBeNull();
    expect(notify).toHaveBeenCalledTimes(1);
    expect(notify.mock.calls[0][0]).not.toMatch(/hop\./);
  });

  it('treats an id that now belongs to a chart as gone (never patches the wrong kind)', () => {
    const { state, edit, applier } = setup();
    const chart = chartElementFromSpec(chartSpec(), state.getDeck(), { lang: 'en' });
    edit.addElementTo(state.getSlide().id, chart);
    const before = state.getSlide().elements.length;
    expect(applier.applyTable(tableResult(grid(2, 2)), chart.id)).toBe(true);
    expect(state.getSlide().elements).toHaveLength(before + 1);
    expect((findElementInDeck(state.getDeck(), chart.id)?.element as ChartElement).chartType).toBe('column');
  });

  it('keeps the pane open (false) for a result of the other kind', () => {
    const { applier, state } = setup();
    const before = state.getSlide().elements.length;
    expect(applier.applyTable(chartResult(chartSpec()), null)).toBe(false);
    expect(applier.applyChart(tableResult(grid(2, 2)), null)).toBe(false);
    expect(state.getSlide().elements).toHaveLength(before);
  });

  it('warns when the table spills below the slide', () => {
    const { applier, notify } = setup();
    expect(applier.applyTable(tableResult(grid(30, 3)), null)).toBe(true);
    expect(notify.mock.calls[0][0].split('\n').length).toBe(2);
  });

  it('survives hostile text (RTL, Korean, markup, 100k characters)', () => {
    const { applier, state } = setup();
    const texts = ['مرحبا', '한글', '<b onclick=1>', 'z'.repeat(100_000)];
    expect(applier.applyTable(tableResult(grid(2, 2, (r, c) => texts[r * 2 + c])), null)).toBe(true);
    const el = state.getSlide().elements.at(-1) as TableElement;
    expect(el.rows[0].cells[0].text).toBe('مرحبا');
    expect(el.rows[1].cells[1].text.length).toBeLessThanOrEqual(1000);
  });
});

describe('createSheetApplier charts', () => {
  it.each(CHART_KINDS)('inserts a %s chart as one undo step', (kind) => {
    const { state, applier, undoSteps } = setup();
    const before = state.getSlide().elements.length;
    expect(applier.applyChart(chartResult(chartSpec(kind)), null)).toBe(true);
    const el = state.getSlide().elements.at(-1) as ChartElement;
    expect([el.kind, el.chartType]).toEqual(['chart', kind]);
    expect(undoSteps()).toBe(1);
    expect(state.getSlide().elements).toHaveLength(before);
  });

  it('updates the bound chart in place and leaves geometry, rotation, animation and z-order alone', () => {
    const { state, edit, applier } = setup();
    const chart = chartElementFromSpec(chartSpec('column'), state.getDeck(), { lang: 'en', id: 'chart-1' });
    Object.assign(chart, { x: 31, y: 41, w: 320, h: 210, rotation: 9, animation: 'zoomIn' });
    edit.addElementTo(state.getSlide().id, chart);
    const z = (findElementInDeck(state.getDeck(), 'chart-1')?.element as ChartElement).zIndex;

    expect(applier.applyChart(chartResult(chartSpec('doughnut', { title: 'New', categories: ['x'], series: [{ name: 'S', values: [3] }] })), 'chart-1')).toBe(true);
    const el = findElementInDeck(state.getDeck(), 'chart-1')?.element as ChartElement;
    expect([el.id, el.chartType, el.title, el.categories]).toEqual(['chart-1', 'doughnut', 'New', ['x']]);
    expect([el.x, el.y, el.w, el.h, el.rotation, el.animation, el.zIndex]).toEqual([31, 41, 320, 210, 9, 'zoomIn', z]);
    expect(state.getSlide().elements.filter((e) => e.kind === 'chart')).toHaveLength(1);
  });

  it('falls back to a NEW chart when the target is gone, and says so', () => {
    const { state, edit, applier, notify } = setup();
    const chart = chartElementFromSpec(chartSpec(), state.getDeck(), { lang: 'en', id: 'gone' });
    edit.addElementTo(state.getSlide().id, chart);
    edit.deleteElement('gone');
    const before = state.getSlide().elements.length;
    expect(applier.applyChart(chartResult(chartSpec('line')), 'gone')).toBe(true);
    expect(state.getSlide().elements).toHaveLength(before + 1);
    expect(notify).toHaveBeenCalledTimes(1);
  });

  it('applies two quick edits as two separate undo steps', () => {
    const { state, edit, applier, undoSteps } = setup();
    const chart = chartElementFromSpec(chartSpec(), state.getDeck(), { lang: 'en', id: 'c' });
    edit.addElementTo(state.getSlide().id, chart);
    applier.applyChart(chartResult(chartSpec('bar')), 'c');
    applier.applyChart(chartResult(chartSpec('pie')), 'c');
    expect(undoSteps()).toBe(3); // the insert and each of the two edits
  });
});
