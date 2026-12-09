import { describe, expect, it, vi } from 'vitest';
import type { ChartSpec } from '../../charts/chart-spec';
import { createScratchDeck } from '../../presentation/side-canvas/canvas-deck';
import { newTextBox, placeOnCanvas } from '../../presentation/side-canvas/canvas-elements';
import { deckToGraphicSpec } from '../../presentation/side-canvas/canvas-spec';
import type { GraphicSpec } from '../graphic-spec/graphic-spec-codec';
import { createWorkspaceTransferHub } from '../workspace-transfer';
import {
  createDocCanvasBridge,
  fingerprintSpec,
  type DocCanvasBridgeDeps,
  type DocGraphicsPort,
} from './doc-canvas-bridge';
import type { PngInsertResult } from './doc-image-insert';
import type { PictureReplaceResult } from './doc-picture-spec';

const PNG = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...new Array(40).fill(1)]);
const POSITION = { sec: 0, ppi: 2, ci: 0 };

function diagramSpec(texts = 3): GraphicSpec {
  const deck = createScratchDeck('wide');
  for (let i = 0; i < texts; i += 1) placeOnCanvas(deck, newTextBox({ w: 640, h: 360 }, `t${i}`));
  return deckToGraphicSpec(deck);
}

const CHART: ChartSpec = { kind: 'column', title: 'Q', categories: ['a', 'b'], series: [{ name: 's', values: [1, 2] }], legend: true };

function setup(overrides: Partial<DocCanvasBridgeDeps> = {}, graphics: Partial<DocGraphicsPort> = {}) {
  const notify = vi.fn();
  const port: DocGraphicsPort = {
    insertPng: vi.fn((): PngInsertResult => ({ ok: true, picture: { sec: 0, ppi: 1, ci: 0 }, anchor: 'cursor', specCarried: true })),
    readSelectedPictureSpec: vi.fn(() => null),
    readPictureSpecAt: vi.fn(() => null),
    replacePicture: vi.fn((): PictureReplaceResult => ({ ok: true, position: POSITION, specCarried: true })),
    ...graphics,
  };
  const hub = createWorkspaceTransferHub();
  const bridge = createDocCanvasBridge({
    graphics: port,
    hub,
    hasDocument: () => true,
    notify,
    t: (key, params) => (params ? `${key}:${JSON.stringify(params)}` : key),
    renderChartPng: async () => ({ bytes: PNG, logicalWidth: 640, logicalHeight: 380 }),
    ...overrides,
  });
  return { bridge, notify, port, hub };
}

describe('doc canvas bridge: insert', () => {
  it('inserts with the spec carrier and says so', () => {
    const { bridge, port, notify } = setup();
    const spec = diagramSpec();
    const outcome = bridge.commitGraphic({ png: PNG, widthPx: 640, heightPx: 360, spec, summary: 'Diagram: t0' });
    expect(outcome).toEqual({ ok: true, mode: 'inserted', reeditable: true });
    const request = vi.mocked(port.insertPng).mock.calls[0][0];
    expect(request.spec).toEqual(spec);
    expect(request.altText).toBe('Diagram: t0');
    expect(request.widthPx).toBe(640);
    expect(notify).toHaveBeenCalledTimes(1);
    expect(notify).toHaveBeenCalledWith('hop.docCanvas.toast.inserted');
  });

  it('inserts the picture without the spec when it is over the carrier cap and warns', () => {
    const { bridge, port, notify } = setup();
    const deck = createScratchDeck('wide');
    for (let i = 0; i < 200; i += 1) {
      const noise = Array.from({ length: 200 }, () => Math.floor(Math.random() * 36).toString(36)).join('');
      placeOnCanvas(deck, newTextBox({ w: 640, h: 360 }, noise));
    }
    const outcome = bridge.commitGraphic({ png: PNG, widthPx: 640, heightPx: 360, spec: deckToGraphicSpec(deck) });
    expect(outcome).toEqual({ ok: true, mode: 'inserted', reeditable: false });
    expect(vi.mocked(port.insertPng).mock.calls[0][0].spec).toBeUndefined();
    expect(notify).toHaveBeenCalledWith('hop.docCanvas.toast.notReeditable');
    // one message: "inserted as a plain picture" already says that it was inserted
    expect(notify).not.toHaveBeenCalledWith('hop.docCanvas.toast.inserted');
    expect(notify).toHaveBeenCalledTimes(1);
  });

  it('also warns when the engine could not embed the spec', () => {
    const { bridge, notify } = setup({}, { insertPng: () => ({ ok: true, picture: { sec: 0, ppi: 0, ci: 0 }, anchor: 'cursor', specCarried: false }) });
    expect(bridge.commitGraphic({ png: PNG, widthPx: 1, heightPx: 1, spec: diagramSpec() })).toMatchObject({ reeditable: false });
    expect(notify).toHaveBeenCalledWith('hop.docCanvas.toast.notReeditable');
  });

  it('does not warn about re-editing for graphics that never had a spec', () => {
    const { bridge, notify } = setup();
    expect(bridge.commitGraphic({ png: PNG, widthPx: 10, heightPx: 10 })).toEqual({ ok: true, mode: 'inserted', reeditable: null });
    expect(notify).not.toHaveBeenCalledWith('hop.docCanvas.toast.notReeditable');
  });

  it('explains a table caret (picture goes below the table)', () => {
    const { bridge, notify } = setup({}, { insertPng: () => ({ ok: true, picture: { sec: 0, ppi: 5, ci: 0 }, anchor: 'below-table', specCarried: true }) });
    bridge.commitGraphic({ png: PNG, widthPx: 10, heightPx: 10, spec: diagramSpec() });
    expect(notify).toHaveBeenCalledWith('hop.docCanvas.toast.insertedBelowTable');
    expect(notify).not.toHaveBeenCalledWith('hop.docCanvas.toast.inserted');
  });

  it('tells the user when the picture went to the end of the document because the caret was not in the body (doc-08)', () => {
    const { bridge, notify } = setup({}, { insertPng: () => ({ ok: true, picture: { sec: 0, ppi: 9, ci: 0 }, anchor: 'document-end', specCarried: true }) });
    bridge.commitGraphic({ png: PNG, widthPx: 10, heightPx: 10, spec: diagramSpec() });
    expect(notify).toHaveBeenCalledWith('hop.docInsertNotices.atEnd');
    expect(notify).not.toHaveBeenCalledWith('hop.docCanvas.toast.inserted');
    expect(notify).toHaveBeenCalledTimes(1);
  });

  it('says "open a document" and inserts nothing without a document', () => {
    const { bridge, port, notify } = setup({ hasDocument: () => false });
    expect(bridge.commitGraphic({ png: PNG, widthPx: 1, heightPx: 1 })).toEqual({ ok: false, reason: 'no-document' });
    expect(port.insertPng).not.toHaveBeenCalled();
    expect(notify).toHaveBeenCalledWith('hop.docCanvas.toast.noDocument');
  });

  it('maps engine failures to messages', () => {
    const cases: Array<[PngInsertResult, string, string]> = [
      [{ ok: false, reason: 'no-document' }, 'no-document', 'hop.docCanvas.toast.noDocument'],
      [{ ok: false, reason: 'not-editable' }, 'not-editable', 'hop.docCanvas.toast.notEditable'],
      [{ ok: false, reason: 'engine-error' }, 'failed', 'hop.docCanvas.toast.insertFailed'],
      [{ ok: false, reason: 'invalid-image' }, 'failed', 'hop.docCanvas.toast.insertFailed'],
    ];
    for (const [result, reason, text] of cases) {
      const { bridge, notify } = setup({}, { insertPng: () => result });
      expect(bridge.commitGraphic({ png: PNG, widthPx: 1, heightPx: 1 })).toEqual({ ok: false, reason });
      expect(notify).toHaveBeenCalledWith(text);
    }
  });
});

describe('doc canvas bridge: re-edit in place', () => {
  function editSetup(current: GraphicSpec | null | 'same', replace?: DocGraphicsPort['replacePicture']) {
    const original = diagramSpec(2);
    const ctx = setup({}, {
      readPictureSpecAt: () => (current === 'same' ? original : current),
      ...(replace ? { replacePicture: replace } : {}),
    });
    const target = { spec: original, position: POSITION, fingerprint: fingerprintSpec(original) };
    return { ...ctx, original, target };
  }

  it('replaces the picture when it still carries the spec that was opened', () => {
    const { bridge, port, notify, target } = editSetup('same');
    const edited = diagramSpec(4);
    const outcome = bridge.commitGraphic({ png: PNG, widthPx: 640, heightPx: 360, spec: edited, target });
    expect(outcome).toEqual({ ok: true, mode: 'updated', reeditable: true });
    expect(port.replacePicture).toHaveBeenCalledWith(POSITION, PNG, edited, undefined);
    expect(port.insertPng).not.toHaveBeenCalled();
    expect(notify).toHaveBeenCalledWith('hop.docCanvas.toast.updated');
  });

  it('hands the summary of the NEW content to the engine so the alt text is not stale (doc-03)', () => {
    const { bridge, port, target } = editSetup('same');
    const edited = diagramSpec(4);
    bridge.commitGraphic({ png: PNG, widthPx: 640, heightPx: 360, spec: edited, summary: 'Diagram: new', target });
    expect(port.replacePicture).toHaveBeenCalledWith(POSITION, PNG, edited, 'Diagram: new');
  });

  it('inserts a new picture instead of overwriting one that changed meanwhile', () => {
    const { bridge, port, notify, target } = editSetup(diagramSpec(9));
    const outcome = bridge.commitGraphic({ png: PNG, widthPx: 640, heightPx: 360, spec: diagramSpec(4), target });
    expect(outcome).toMatchObject({ ok: true, mode: 'inserted' });
    expect(port.replacePicture).not.toHaveBeenCalled();
    expect(notify).toHaveBeenCalledWith('hop.docCanvas.toast.editTargetGone');
  });

  it('inserts anew when the picture is gone', () => {
    const { bridge, port, notify, target } = editSetup(null);
    bridge.commitGraphic({ png: PNG, widthPx: 1, heightPx: 1, spec: diagramSpec(1), target });
    expect(port.insertPng).toHaveBeenCalledTimes(1);
    expect(notify).toHaveBeenCalledWith('hop.docCanvas.toast.editTargetGone');
  });

  it('falls back to insert when the engine cannot find the picture', () => {
    const { bridge, port, target } = editSetup('same', () => ({ ok: false, reason: 'not-found' }));
    bridge.commitGraphic({ png: PNG, widthPx: 1, heightPx: 1, spec: diagramSpec(1), target });
    expect(port.insertPng).toHaveBeenCalledTimes(1);
  });

  it('reports a failed replace and warns when the new spec did not fit', () => {
    const first = editSetup('same', () => ({ ok: false, reason: 'engine-error' }));
    expect(first.bridge.commitGraphic({ png: PNG, widthPx: 1, heightPx: 1, spec: diagramSpec(3), target: first.target })).toEqual({ ok: false, reason: 'failed' });
    expect(first.notify).toHaveBeenCalledWith('hop.docCanvas.toast.insertFailed');
    const second = editSetup('same', () => ({ ok: true, position: POSITION, specCarried: false }));
    expect(second.bridge.commitGraphic({ png: PNG, widthPx: 1, heightPx: 1, spec: diagramSpec(3), target: second.target })).toMatchObject({ reeditable: false });
    expect(second.notify).toHaveBeenCalledWith('hop.docCanvas.toast.notReeditable');
  });

  it('reads the selected picture as an edit target with a stable fingerprint', () => {
    const spec = diagramSpec(2);
    const { bridge } = setup({}, { readSelectedPictureSpec: () => ({ spec, position: POSITION }) });
    const target = bridge.readEditTarget();
    expect(target?.position).toEqual(POSITION);
    expect(target?.fingerprint).toBe(fingerprintSpec(spec));
    expect(fingerprintSpec(diagramSpec(3))).not.toBe(fingerprintSpec(spec));
    expect(setup().bridge.readEditTarget()).toBeNull();
  });
});

describe('doc canvas bridge: charts and hub receivers', () => {
  it('renders a chart and inserts it with a chart carrier', async () => {
    const { bridge, port, notify } = setup();
    const outcome = await bridge.commitChart(CHART);
    expect(outcome.ok).toBe(true);
    const request = vi.mocked(port.insertPng).mock.calls[0][0];
    expect(request.spec?.kind).toBe('chart');
    expect(request.widthPx).toBe(640);
    expect(request.heightPx).toBe(380);
    expect(request.altText).toBe('hop.docCanvas.alt.chart: Q');
    expect(notify).toHaveBeenCalledWith('hop.docCanvas.toast.insertedChart');
  });

  it('refuses empty charts and reports a failed render', async () => {
    const { bridge, notify, port } = setup();
    expect(await bridge.commitChart({ ...CHART, series: [] })).toEqual({ ok: false, reason: 'failed' });
    expect(notify).toHaveBeenCalledWith('hop.docCanvas.toast.chartEmpty');
    const broken = setup({ renderChartPng: async () => { throw new Error('boom'); } });
    expect(await broken.bridge.commitChart(CHART)).toEqual({ ok: false, reason: 'failed' });
    expect(broken.notify).toHaveBeenCalledWith('hop.docCanvas.toast.renderFailed');
    expect(port.insertPng).not.toHaveBeenCalled();
  });

  it('says "open a document" for charts without rendering', async () => {
    const render = vi.fn();
    const { bridge, notify } = setup({ hasDocument: () => false, renderChartPng: render });
    expect(await bridge.commitChart(CHART)).toEqual({ ok: false, reason: 'no-document' });
    expect(render).not.toHaveBeenCalled();
    expect(notify).toHaveBeenCalledWith('hop.docCanvas.toast.noDocument');
  });

  it('registers doc.chart and doc.graphic receivers on the hub and removes them on dispose', async () => {
    const { bridge, port, hub } = setup();
    expect(hub.hasReceiver('doc.chart')).toBe(true);
    expect(hub.hasReceiver('doc.graphic')).toBe(true);
    expect(await hub.send('doc.chart', { spec: { kind: 'pie', categories: ['x'], series: [{ name: 's', values: [3] }] } })).toEqual({ ok: true });
    expect(vi.mocked(port.insertPng).mock.calls[0][0].spec?.kind).toBe('chart');
    const spec = diagramSpec(1);
    expect(await hub.send('doc.graphic', { png: PNG, widthPx: 100, heightPx: 50, spec, altText: 'a' })).toEqual({ ok: true });
    expect(vi.mocked(port.insertPng).mock.calls[1][0].spec).toEqual(spec);
    bridge.dispose();
    expect(hub.hasReceiver('doc.chart')).toBe(false);
    expect(await hub.send('doc.graphic', { png: PNG, widthPx: 1, heightPx: 1 })).toEqual({ ok: false, reason: 'no-receiver' });
  });

  it('rejects hub payloads that cannot be inserted', async () => {
    const closed = setup({ hasDocument: () => false });
    expect(await closed.hub.send('doc.chart', { spec: { kind: 'column', categories: ['a'], series: [{ name: 's', values: [1] }] } })).toEqual({ ok: false, reason: 'rejected' });
    expect(await closed.hub.send('doc.graphic', { png: PNG, widthPx: 1, heightPx: 1 })).toEqual({ ok: false, reason: 'rejected' });
    const open = setup();
    expect(await open.hub.send('doc.chart', { spec: { kind: 'radar' as never, categories: [], series: [] } })).toEqual({ ok: false, reason: 'rejected' });
    expect(open.notify).toHaveBeenCalledWith('hop.docCanvas.toast.chartEmpty');
  });
});
