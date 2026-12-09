import { describe, expect, it, vi } from 'vitest';
import { setLocale } from '@/upstream/i18n';
import '../../hop-i18n';
import { createBlankDeck, type PresentationDeck, type SlideElement } from '../../presentation/model/slide-model';
import { createWorkspaceTransferHub, type TableSnapshot } from '../workspace-transfer';
import { isDeckLike, mountSlideBridge, type SlideBridgeHost } from './slide-bridge';

function fakeHost(over: Partial<{ visible: boolean; openResult: boolean }> = {}) {
  const deck = createBlankDeck('en');
  const added: SlideElement[] = [];
  const host: SlideBridgeHost & { added: SlideElement[]; visible: boolean } = {
    added,
    visible: over.visible ?? false,
    isVisible: () => host.visible,
    getDeck: () => deck,
    getSelection: () => ({ slideId: deck.slides[0].id, slideIndex: 0, elementIds: [] }),
    addElement: (_id, el) => { added.push(el); return true; },
    ensureUserDeck: () => false,
    openDeck: vi.fn(async (_deck: PresentationDeck) => over.openResult ?? true),
  };
  return host;
}

const table = (): TableSnapshot => ({ rows: 2, cols: 2, cells: [[{ text: 'a' }, { text: 'b' }], [{ text: 'c' }, { text: 'd' }]] });
const chart = () => ({ spec: { kind: 'area' as const, categories: ['a', 'b'], series: [{ name: 's', values: [1, 2] }], showLegend: true } });

function mount(host: SlideBridgeHost | null) {
  setLocale('en');
  const hub = createWorkspaceTransferHub();
  const notify = vi.fn();
  const showSlides = vi.fn();
  const bridge = mountSlideBridge({ getSlideHost: () => host, showSlides, notify, hub });
  return { hub, notify, showSlides, bridge };
}

describe('mountSlideBridge', () => {
  it('registers the three receivers and removes them on dispose', () => {
    const { hub, bridge } = mount(fakeHost());
    for (const kind of ['slide.table', 'slide.chart', 'deck.open'] as const) expect(hub.hasReceiver(kind)).toBe(true);
    bridge.dispose();
    for (const kind of ['slide.table', 'slide.chart', 'deck.open'] as const) expect(hub.hasReceiver(kind)).toBe(false);
  });

  it('adds a table to the current slide WITHOUT switching workspaces and offers "Go to slides"', async () => {
    const host = fakeHost({ visible: false });
    const { hub, notify, showSlides } = mount(host);
    await expect(hub.send('slide.table', table())).resolves.toEqual({ ok: true });
    expect(host.added).toHaveLength(1);
    expect(showSlides).not.toHaveBeenCalled();
    expect(notify).toHaveBeenCalledTimes(1);
    const action = notify.mock.calls[0][1];
    expect(action.label).toBeTruthy();
    action.onClick();
    expect(showSlides).toHaveBeenCalledTimes(1);
  });

  it('adds a chart (area) the same way, with no action while the slides are on screen', async () => {
    const host = fakeHost({ visible: true });
    const { hub, notify } = mount(host);
    await expect(hub.send('slide.chart', chart())).resolves.toEqual({ ok: true });
    expect(host.added[0].kind === 'chart' && host.added[0].chartType).toBe('area');
    expect(notify.mock.calls[0][1]).toBeUndefined();
  });

  it('rejects malformed payloads with a toast and leaves the deck alone', async () => {
    const host = fakeHost();
    const { hub, notify } = mount(host);
    await expect(hub.send('slide.table', { rows: 1, cols: 1, cells: [] } as never)).resolves.toEqual({ ok: false, reason: 'rejected' });
    await expect(hub.send('slide.chart', { spec: { kind: 'nope' } } as never)).resolves.toEqual({ ok: false, reason: 'rejected' });
    expect(host.added).toHaveLength(0);
    expect(notify).toHaveBeenCalledTimes(2);
  });

  it('rejects (with a toast) while the slide host does not exist yet', async () => {
    const { hub, notify } = mount(null);
    await expect(hub.send('slide.table', table())).resolves.toEqual({ ok: false, reason: 'rejected' });
    await expect(hub.send('slide.chart', chart())).resolves.toEqual({ ok: false, reason: 'rejected' });
    await expect(hub.send('deck.open', { deck: createBlankDeck('en') })).resolves.toEqual({ ok: false, reason: 'rejected' });
    expect(notify).toHaveBeenCalledTimes(2);
  });

  it('opens a deck as unsaved work: shows the slides FIRST so the discard dialog covers the deck it replaces', async () => {
    const host = fakeHost();
    const order: string[] = [];
    const { hub, showSlides } = mount(host);
    showSlides.mockImplementation(() => order.push('show'));
    (host.openDeck as ReturnType<typeof vi.fn>).mockImplementation(async () => { order.push('open'); return true; });
    const deck = createBlankDeck('en', 'From the document');
    await expect(hub.send('deck.open', { deck })).resolves.toEqual({ ok: true });
    expect(order).toEqual(['show', 'open']);
    expect(host.openDeck).toHaveBeenCalledWith(deck, { markDirty: true });
  });

  it('passes the suggested file name to the deck (and ignores an empty or non-string one)', async () => {
    const host = fakeHost();
    const { hub } = mount(host);
    const deck = createBlankDeck('en', 'Named');
    await hub.send('deck.open', { deck, name: 'Report.pptx' });
    expect(host.openDeck).toHaveBeenLastCalledWith(deck, { markDirty: true, name: 'Report.pptx' });
    await hub.send('deck.open', { deck, name: '' });
    expect(host.openDeck).toHaveBeenLastCalledWith(deck, { markDirty: true });
    await hub.send('deck.open', { deck, name: 42 as never });
    expect(host.openDeck).toHaveBeenLastCalledWith(deck, { markDirty: true });
  });

  it('reports a refused deck (the user kept the current one) as rejected', async () => {
    const { hub } = mount(fakeHost({ openResult: false }));
    await expect(hub.send('deck.open', { deck: createBlankDeck('en') })).resolves.toEqual({ ok: false, reason: 'rejected' });
  });

  it('never opens a payload that is not a deck, and does not even switch workspaces for it', async () => {
    const host = fakeHost();
    const { hub, showSlides } = mount(host);
    for (const payload of [undefined, null, { deck: null }, { deck: { slides: [] } }, { deck: 'x' }]) {
      await expect(hub.send('deck.open', payload as never)).resolves.toEqual({ ok: false, reason: 'rejected' });
    }
    expect(host.openDeck).not.toHaveBeenCalled();
    expect(showSlides).not.toHaveBeenCalled();
  });

  it('keeps working after a failed hand-over (rapid sends)', async () => {
    const host = fakeHost();
    const { hub } = mount(host);
    await hub.send('slide.table', null as never);
    await Promise.all([hub.send('slide.table', table()), hub.send('slide.table', table()), hub.send('slide.chart', chart())]);
    expect(host.added).toHaveLength(3);
  });
});

describe('isDeckLike', () => {
  it('accepts a real deck', () => {
    expect(isDeckLike(createBlankDeck('ko'))).toBe(true);
  });

  it.each([
    ['null', null],
    ['a number', 3],
    ['no slides', { ...createBlankDeck('en'), slides: [] }],
    ['slides not an array', { ...createBlankDeck('en'), slides: 'x' }],
    ['zero width', { ...createBlankDeck('en'), slideWidthPt: 0 }],
    ['NaN height', { ...createBlankDeck('en'), slideHeightPt: Number.NaN }],
    ['no theme', { ...createBlankDeck('en'), themeId: undefined }],
    ['no title', { ...createBlankDeck('en'), title: undefined }],
    ['a slide without elements', { ...createBlankDeck('en'), slides: [{ id: 's' }] }],
    ['a null slide', { ...createBlankDeck('en'), slides: [null] }],
  ])('rejects %s', (_name, value) => {
    expect(isDeckLike(value)).toBe(false);
  });
});
