/**
 * The controller's contract with the document (doc-02 / doc-07): the pane belongs to the document it was opened
 * for, and the keyboard focus goes back to the page when the pane is done. The DOM pieces (pane, chart sheet,
 * renderer) are replaced by fakes; the real session, bridge contract and controller logic run.
 */
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { newShape } from './canvas-elements';
import { CanvasSession } from './canvas-session';

interface FakePane {
  options: { onApply(): void; onClose(): void };
  askDiscard: ReturnType<typeof vi.fn>;
  destroy: ReturnType<typeof vi.fn>;
}

const created: FakePane[] = [];
let chartOptions: { onApply(spec: unknown): boolean | Promise<boolean>; onClose(): void } | null = null;

vi.mock('./canvas-pane', () => ({
  createCanvasPane: (options: FakePane['options']) => {
    const pane = {
      options,
      editor: {},
      focus: vi.fn(),
      setBusy: vi.fn(),
      setHidden: vi.fn(),
      refresh: vi.fn(),
      askDiscard: vi.fn((onDiscard: () => void) => onDiscard()),
      destroy: vi.fn(),
    };
    created.push(pane as unknown as FakePane);
    return pane;
  },
}));

vi.mock('./canvas-render', () => ({
  renderCanvasPng: async () => ({ bytes: new Uint8Array([1]), logicalWidth: 10, logicalHeight: 10 }),
}));

vi.mock('./canvas-chart-mode', () => ({
  DIAGRAM_CHART_KINDS: [],
  openChartMode: (options: NonNullable<typeof chartOptions>) => {
    chartOptions = options;
    return { isOpen: () => true, focus: vi.fn(), destroy: vi.fn() };
  },
}));

const { createDocCanvasController } = await import('./canvas-controller');

function setup(initialToken: string | null = 'doc-a') {
  let token = initialToken;
  const bridge = {
    hasDocument: () => true,
    documentToken: vi.fn(() => token),
    focusEditor: vi.fn(),
    readEditTarget: () => null,
    commitGraphic: vi.fn(() => ({ ok: true, mode: 'inserted', reeditable: true })),
    commitChart: vi.fn(async () => ({ ok: true, mode: 'inserted', reeditable: true })),
    dispose: vi.fn(),
  };
  const notify = vi.fn();
  const controller = createDocCanvasController({
    getContainer: () => ({}) as HTMLElement,
    getBridge: () => bridge as never,
    t: (key) => key,
    notify,
  });
  return { bridge, notify, controller, setToken: (value: string | null) => { token = value; } };
}

/** open a diagram pane whose session already holds one shape; returns the fake pane */
function openWithContent(controller: ReturnType<typeof setup>['controller']): FakePane {
  const original = CanvasSession.blank;
  vi.spyOn(CanvasSession, 'blank').mockImplementation((ratio, background) => {
    const session = original.call(CanvasSession, ratio, background);
    session.add(newShape('rect', session.size));
    return session;
  });
  controller.openDiagram();
  return created[created.length - 1]!;
}

beforeEach(() => {
  created.length = 0;
  chartOptions = null;
  vi.stubGlobal('document', { activeElement: null });
});

describe('side canvas controller and the document it belongs to', () => {
  it('inserts into the document the pane was opened for and puts the keyboard focus back on the page', async () => {
    const { controller, bridge } = setup();
    const pane = openWithContent(controller);
    pane.options.onApply();
    await vi.waitFor(() => expect(bridge.commitGraphic).toHaveBeenCalledTimes(1));
    expect(pane.destroy).toHaveBeenCalledTimes(1);
    expect(bridge.focusEditor).toHaveBeenCalledTimes(1);
  });

  it('refuses to apply into ANOTHER document and keeps the pane open (doc-07)', async () => {
    const { controller, bridge, notify, setToken } = setup('tab:1');
    const pane = openWithContent(controller);
    setToken('tab:2'); // the user switched to a different document tab meanwhile
    pane.options.onApply();
    await Promise.resolve();
    expect(bridge.commitGraphic).not.toHaveBeenCalled();
    expect(notify).toHaveBeenCalledWith('hop.docInsertNotices.otherDocument');
    expect(pane.destroy).not.toHaveBeenCalled();
    expect(controller.isOpen()).toBe(true);

    // back in the original document the same pane applies normally
    setToken('tab:1');
    pane.options.onApply();
    await vi.waitFor(() => expect(bridge.commitGraphic).toHaveBeenCalledTimes(1));
  });

  it('closing the pane (also after discarding edits) restores the keyboard focus (doc-02)', () => {
    const { controller, bridge } = setup();
    const pane = openWithContent(controller);
    pane.options.onClose(); // the session is dirty, so the fake pane confirms the discard
    expect(pane.askDiscard).toHaveBeenCalledTimes(1);
    expect(pane.destroy).toHaveBeenCalledTimes(1);
    expect(bridge.focusEditor).toHaveBeenCalledTimes(1);
    expect(controller.isOpen()).toBe(false);
  });

  it('an unknown document token (no engine yet) never blocks Apply', async () => {
    const { controller, bridge } = setup(null);
    const pane = openWithContent(controller);
    pane.options.onApply();
    await vi.waitFor(() => expect(bridge.commitGraphic).toHaveBeenCalledTimes(1));
  });

  it('the standalone chart sheet follows the same rules (doc-02 / doc-07)', async () => {
    const { controller, bridge, notify, setToken } = setup('tab:5');
    controller.openChart();
    expect(chartOptions).not.toBeNull();
    setToken('tab:6');
    expect(await chartOptions!.onApply({ kind: 'column' })).toBe(false);
    expect(bridge.commitChart).not.toHaveBeenCalled();
    expect(notify).toHaveBeenCalledWith('hop.docInsertNotices.otherDocument');

    setToken('tab:5');
    expect(await chartOptions!.onApply({ kind: 'column' })).toBe(true);
    expect(bridge.commitChart).toHaveBeenCalledTimes(1);
    chartOptions!.onClose();
    expect(bridge.focusEditor).toHaveBeenCalledTimes(1);
  });
});
