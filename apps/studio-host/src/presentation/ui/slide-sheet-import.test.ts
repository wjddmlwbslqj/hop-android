import { describe, expect, it, vi } from 'vitest';
import { setLocale } from '@/upstream/i18n';
import '../../hop-i18n';
import { createWorkspaceTransferHub, type ChartTransfer, type TableSnapshot } from '../../host/workspace-transfer';
import { createBlankDeck, type SlideElement } from '../model/slide-model';
import { createSheetImport, IMPORT_MAX_COLS, IMPORT_MAX_ROWS } from './slide-sheet-import';
import type { SlideImportHost } from './slide-sheet-receive';

function host(): SlideImportHost & { added: SlideElement[] } {
  const deck = createBlankDeck('en');
  const added: SlideElement[] = [];
  return {
    added,
    isVisible: () => true,
    getDeck: () => deck,
    getSelection: () => ({ slideId: deck.slides[0].id, slideIndex: 0, elementIds: [] }),
    addElement: (_id, el) => { added.push(el); return true; },
    ensureUserDeck: () => false,
  };
}

const table = (rows = 3, cols = 2): TableSnapshot => ({
  rows,
  cols,
  cells: Array.from({ length: rows }, (_a, r) => Array.from({ length: cols }, (_b, c) => ({ text: `${r}${c}` }))),
});
const chartTransfer = (): ChartTransfer => ({
  spec: { kind: 'bar', categories: ['a'], series: [{ name: 's', values: [1] }], showLegend: true },
});

function setup(over: { open?: boolean; legacy?: () => { headers: string[]; rows: string[][] } | null } = {}) {
  setLocale('en');
  const hub = createWorkspaceTransferHub();
  const h = host();
  const notify = vi.fn();
  const imports = createSheetImport({ host: h, hub, isSheetOpen: () => over.open ?? true, legacyTable: over.legacy, notify });
  return { hub, h, notify, imports };
}

describe('createSheetImport.importTable', () => {
  it('asks the sheet for a small range (the readable-table cap) and adds the answer', () => {
    const { hub, h, imports, notify } = setup();
    const query = vi.fn(() => table(3, 2));
    hub.registerQuery('sheet.requestSelection', query);
    expect(imports.importTable()).toBe(true);
    expect(query).toHaveBeenCalledWith({ maxRows: IMPORT_MAX_ROWS, maxCols: IMPORT_MAX_COLS });
    expect(h.added).toHaveLength(1);
    expect(notify).toHaveBeenCalledTimes(1);
  });

  it('says so when the sheet workspace was never opened, and asks nothing', () => {
    const { hub, h, imports, notify } = setup({ open: false });
    const query = vi.fn(() => table());
    hub.registerQuery('sheet.requestSelection', query);
    expect(imports.importTable()).toBe(false);
    expect(query).not.toHaveBeenCalled();
    expect(h.added).toHaveLength(0);
    expect(notify).toHaveBeenCalledTimes(1);
    expect(notify.mock.calls[0][0]).not.toMatch(/hop\./);
  });

  it('says so when nothing is selected in the sheet', () => {
    const { hub, h, imports, notify } = setup();
    hub.registerQuery('sheet.requestSelection', () => null);
    expect(imports.importTable()).toBe(false);
    expect(h.added).toHaveLength(0);
    expect(notify).toHaveBeenCalledTimes(1);
  });

  it('falls back to the legacy table only while nobody answers the hub query', () => {
    const legacy = vi.fn(() => ({ headers: ['A', 'B'], rows: [['1', '2']] }));
    const { h, imports } = setup({ legacy });
    expect(imports.importTable()).toBe(true);
    expect(legacy).toHaveBeenCalledTimes(1);
    expect(h.added[0].kind).toBe('table');
  });

  it('prefers the hub over the legacy table', () => {
    const legacy = vi.fn(() => ({ headers: ['A'], rows: [] }));
    const { hub, imports } = setup({ legacy });
    hub.registerQuery('sheet.requestSelection', () => table());
    imports.importTable();
    expect(legacy).not.toHaveBeenCalled();
  });

  it('reports no table when neither the hub nor the legacy path has one', () => {
    const { imports, notify } = setup({ legacy: () => null });
    expect(imports.importTable()).toBe(false);
    expect(notify).toHaveBeenCalledTimes(1);
  });

  it('survives a sheet query that throws (the hub answers null)', () => {
    const { hub, imports, notify } = setup();
    hub.registerQuery('sheet.requestSelection', () => { throw new Error('boom'); });
    expect(imports.importTable()).toBe(false);
    expect(notify).toHaveBeenCalledTimes(1);
  });

  it('rapid clicks add one element per click and never throw', () => {
    const { hub, h, imports } = setup();
    hub.registerQuery('sheet.requestSelection', () => table());
    for (let i = 0; i < 5; i += 1) imports.importTable();
    expect(h.added).toHaveLength(5);
    expect(new Set(h.added.map((e) => e.id)).size).toBe(5);
  });
});

describe('createSheetImport.importChart', () => {
  it('adds the chart the sheet would send', () => {
    const { hub, h, imports } = setup();
    hub.registerQuery('sheet.requestChart', () => chartTransfer());
    expect(imports.importChart()).toBe(true);
    expect(h.added[0].kind === 'chart' && h.added[0].chartType).toBe('bar');
  });

  it('says so without a sheet, without an answering sheet, and without a chart', () => {
    const closed = setup({ open: false });
    closed.hub.registerQuery('sheet.requestChart', () => chartTransfer());
    expect(closed.imports.importChart()).toBe(false);
    expect(closed.notify).toHaveBeenCalledTimes(1);

    const unanswered = setup();
    expect(unanswered.imports.importChart()).toBe(false);
    expect(unanswered.notify).toHaveBeenCalledTimes(1);

    const empty = setup();
    empty.hub.registerQuery('sheet.requestChart', () => null);
    expect(empty.imports.importChart()).toBe(false);
    expect(empty.notify).toHaveBeenCalledTimes(1);
    expect(empty.h.added).toHaveLength(0);
  });

  it('refuses a malformed answer with a toast instead of a broken element', () => {
    const { hub, h, imports, notify } = setup();
    hub.registerQuery('sheet.requestChart', () => ({ spec: { kind: 'column' } }) as never);
    expect(imports.importChart()).toBe(false);
    expect(h.added).toHaveLength(0);
    expect(notify).toHaveBeenCalledTimes(1);
  });
});
