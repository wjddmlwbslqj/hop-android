import { describe, expect, it, vi } from 'vitest';
import { setLocale } from '@/upstream/i18n';
import '../../hop-i18n';
import { CHART_KINDS } from '../../charts/chart-spec';
import type { ChartTransfer, TableSnapshot } from '../../host/workspace-transfer';
import { createBlankDeck, type PresentationDeck, type SlideElement } from '../model/slide-model';
import { createReceiveAnnouncer } from './slide-sheet-announce';
import { chartReceivedMessage, describeLeftOut, receiveFailureMessage, tableReceivedMessage } from './slide-sheet-messages';
import { receiveChart, receiveTable, senderCounts, type SlideImportHost } from './slide-sheet-receive';

interface FakeHost extends SlideImportHost {
  deck: PresentationDeck;
  added: Array<{ slideId: string; element: SlideElement }>;
  visible: boolean;
  placeholder: boolean;
}

function fakeHost(over: Partial<{ visible: boolean; placeholder: boolean; slideId: string | null; refuse: boolean }> = {}): FakeHost {
  const host: FakeHost = {
    deck: createBlankDeck('en'),
    added: [],
    visible: over.visible ?? true,
    placeholder: over.placeholder ?? false,
    isVisible: () => host.visible,
    getDeck: () => host.deck,
    getSelection: () => ({
      slideId: over.slideId === null ? '' : (over.slideId ?? host.deck.slides[0].id),
      slideIndex: 0,
      elementIds: [],
    }),
    addElement(slideId, element) {
      if (over.refuse) return false;
      host.added.push({ slideId, element });
      host.deck.slides.find((s) => s.id === slideId)?.elements.push(element);
      return true;
    },
    ensureUserDeck() {
      const was = host.placeholder;
      host.placeholder = false;
      return was;
    },
  };
  return host;
}

function snapshot(rows: number, cols: number, extra: Partial<TableSnapshot> = {}): TableSnapshot {
  return {
    rows,
    cols,
    cells: Array.from({ length: rows }, (_a, r) => Array.from({ length: cols }, (_b, c) => ({ text: `${r}:${c}` }))),
    ...extra,
  };
}

function chart(kind: ChartTransfer['spec']['kind'] = 'column', extra: Partial<ChartTransfer['spec']> = {}): ChartTransfer {
  return {
    spec: { kind, title: 'T', categories: ['a', 'b'], series: [{ name: 'S', values: [1, 2] }], showLegend: true, ...extra },
    sourceLabel: 'Sheet1',
  };
}

describe('receiveTable', () => {
  it('adds a fitted table to the selected slide as one element', () => {
    const host = fakeHost();
    const result = receiveTable(host, snapshot(4, 3), { name: 'Sheet table' });
    expect(result).toMatchObject({ ok: true, rows: 4, cols: 3, slideIndex: 0, createdDeck: false, visible: true, fits: true });
    expect(host.added).toHaveLength(1);
    expect(host.added[0].element.kind).toBe('table');
    expect(host.added[0].element.name).toBe('Sheet table');
  });

  it('tells a created deck from a used one (placeholder replaced first)', () => {
    const host = fakeHost({ placeholder: true });
    expect(receiveTable(host, snapshot(2, 2), { name: 'n' })).toMatchObject({ ok: true, createdDeck: true });
    expect(receiveTable(host, snapshot(2, 2), { name: 'n' })).toMatchObject({ ok: true, createdDeck: false });
  });

  it('reports hidden slides so the toast can offer "Go to slides"', () => {
    expect(receiveTable(fakeHost({ visible: false }), snapshot(2, 2), { name: 'n' })).toMatchObject({ ok: true, visible: false });
  });

  it('adds the sender\'s own cut to the importer\'s counts', () => {
    const result = receiveTable(fakeHost(), snapshot(40, 20), { name: 'n', sourceCounts: { rows: 4, cols: 1, cells: 2 } });
    expect(result).toMatchObject({ ok: true, counts: { rows: 10 + 4, cols: 5 + 1, cells: 2 } });
  });

  it.each([
    ['null', null],
    ['a string', 'x'],
    ['no cells', { rows: 2, cols: 2 }],
    ['ragged rows', { rows: 2, cols: 2, cells: [[{ text: 'a' }, { text: 'b' }], [{ text: 'c' }]] }],
    ['non-string text', { rows: 1, cols: 1, cells: [[{ text: 5 }]] }],
    ['501 rows', snapshot(501, 1)],
    ['53 columns', snapshot(1, 53)],
    ['zero rows', { rows: 0, cols: 1, cells: [] }],
  ])('rejects %s without touching the deck', (_name, value) => {
    const host = fakeHost({ placeholder: true });
    expect(receiveTable(host, value, { name: 'n' })).toEqual({ ok: false, reason: 'invalid' });
    expect(host.added).toHaveLength(0);
    expect(host.placeholder).toBe(true);
  });

  it('fails cleanly when there is no slide to put it on', () => {
    expect(receiveTable(fakeHost({ slideId: null }), snapshot(2, 2), { name: 'n' })).toEqual({ ok: false, reason: 'no-slide' });
    expect(receiveTable(fakeHost({ refuse: true }), snapshot(2, 2), { name: 'n' })).toEqual({ ok: false, reason: 'no-slide' });
  });

  it('survives hostile cell text without throwing', () => {
    const cells = [['<script>alert(1)</script>', 'مرحبا بالعالم'], ['한글', 'x'.repeat(100_000)]].map((r) => r.map((text) => ({ text })));
    const result = receiveTable(fakeHost(), { rows: 2, cols: 2, cells }, { name: 'n' });
    expect(result).toMatchObject({ ok: true });
    if (result.ok) expect(result.counts.cells).toBe(1);
  });
});

describe('senderCounts', () => {
  it('reads the sheet\'s own truncation, and nothing from junk', () => {
    expect(senderCounts(snapshot(2, 2, { truncated: { rows: 3, cols: 1, cells: 0 } } as never))).toEqual({ rows: 3, cols: 1, cells: 0 });
    expect(senderCounts(snapshot(2, 2))).toBeUndefined();
    expect(senderCounts({ nope: true })).toBeUndefined();
  });
});

describe('receiveChart', () => {
  it.each(CHART_KINDS)('adds a %s chart with its kind mapped exactly', (kind) => {
    const host = fakeHost();
    const result = receiveChart(host, chart(kind));
    expect(result).toMatchObject({ ok: true, kind, series: 1, categories: 2 });
    const added = host.added[0].element;
    expect(added.kind).toBe('chart');
    if (added.kind === 'chart') expect(added.chartType).toBe(kind);
  });

  it('accepts the hub legend flag (showLegend) and keeps it', () => {
    const host = fakeHost();
    receiveChart(host, chart('line', { showLegend: false }));
    const added = host.added[0].element;
    expect(added.kind === 'chart' && added.showLegend).toBe(false);
  });

  it.each([
    ['null', null],
    ['no spec', {}],
    ['unknown kind', { spec: { kind: 'radar', categories: [], series: [] } }],
    ['no series array', { spec: { kind: 'column', categories: [] } }],
    ['empty series', chart('column', { series: [] })],
  ])('rejects %s', (_name, payload) => {
    const host = fakeHost({ placeholder: true });
    expect(receiveChart(host, payload)).toEqual({ ok: false, reason: 'invalid' });
    expect(host.added).toHaveLength(0);
    expect(host.placeholder).toBe(true);
  });

  it('cleans hostile values (NaN, Infinity) before they reach the deck', () => {
    const host = fakeHost();
    receiveChart(host, chart('column', { series: [{ name: 'S', values: [Number.NaN, Number.POSITIVE_INFINITY, 3] }] }));
    const added = host.added[0].element;
    expect(added.kind === 'chart' && added.series[0].values.every(Number.isFinite)).toBe(true);
  });

  it('fails cleanly when there is no slide', () => {
    expect(receiveChart(fakeHost({ slideId: null }), chart())).toEqual({ ok: false, reason: 'no-slide' });
  });
});

describe('messages and announcer', () => {
  it.each(['ko', 'en'] as const)('words every outcome in %s without leaving a raw key', (lang) => {
    setLocale(lang);
    const ok = receiveTable(fakeHost(), snapshot(40, 20, { truncated: { rows: 1, cols: 1, cells: 1 } } as never), { name: 'n' });
    if (!ok.ok) throw new Error('expected ok');
    const lines = [
      tableReceivedMessage({ ...ok, counts: { rows: 2, cols: 1, cells: 3 }, fits: false }),
      tableReceivedMessage({ ...ok, createdDeck: true }),
      chartReceivedMessage({ ok: true, slideIndex: 1, slideCount: 2, createdDeck: false, visible: true, kind: 'pie', series: 1, categories: 3 }),
      chartReceivedMessage({ ok: true, slideIndex: 0, slideCount: 1, createdDeck: true, visible: true, kind: 'pie', series: 1, categories: 3 }),
      receiveFailureMessage('table'),
      receiveFailureMessage('chart'),
      describeLeftOut({ rows: 1, cols: 1, cells: 1 }),
      describeLeftOut({ rows: 5, cols: 2, cells: 7 }),
    ];
    for (const line of lines) {
      expect(line.length).toBeGreaterThan(3);
      expect(line).not.toMatch(/hop\.slideSheetLink|\{[a-z]+\}/);
    }
    setLocale('ko');
  });

  it('describes nothing when nothing was left out and numbers what was', () => {
    setLocale('en');
    expect(describeLeftOut({ rows: 0, cols: 0, cells: 0 })).toBe('');
    const text = describeLeftOut({ rows: 3, cols: 2, cells: 4 });
    expect(text).toContain('3');
    expect(text).toContain('2');
    expect(text).toContain('4');
    setLocale('ko');
  });

  it('toasts ONE message per outcome and offers "Go to slides" only while the slides are hidden', () => {
    setLocale('en');
    const notify = vi.fn();
    const showSlides = vi.fn();
    const announce = createReceiveAnnouncer(notify, showSlides);
    const hidden = receiveTable(fakeHost({ visible: false }), snapshot(2, 2), { name: 'n' });
    expect(announce.table(hidden)).toBe(true);
    expect(notify).toHaveBeenCalledTimes(1);
    const action = notify.mock.calls[0][1];
    expect(action?.label).toBeTruthy();
    action.onClick();
    expect(showSlides).toHaveBeenCalledTimes(1);

    notify.mockClear();
    expect(announce.chart(receiveChart(fakeHost({ visible: true }), chart()))).toBe(true);
    expect(notify).toHaveBeenCalledTimes(1);
    expect(notify.mock.calls[0][1]).toBeUndefined();

    notify.mockClear();
    expect(announce.table({ ok: false, reason: 'invalid' })).toBe(false);
    expect(announce.chart({ ok: false, reason: 'no-slide' })).toBe(false);
    expect(notify).toHaveBeenCalledTimes(2);
    expect(notify.mock.calls.every((call) => call[1] === undefined)).toBe(true);
    setLocale('ko');
  });

  it('offers no action when the host cannot switch workspaces', () => {
    const notify = vi.fn();
    const announce = createReceiveAnnouncer(notify);
    announce.table(receiveTable(fakeHost({ visible: false }), snapshot(2, 2), { name: 'n' }));
    expect(notify.mock.calls[0][1]).toBeUndefined();
  });
});
