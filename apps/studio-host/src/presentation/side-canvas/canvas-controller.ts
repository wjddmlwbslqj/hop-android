/**
 * Opens, applies and closes the side canvas for a document. One pane at a time: a diagram pane, a standalone chart
 * sheet, or the chart sheet temporarily replacing the diagram pane while a chart inside the diagram is edited.
 *
 * The document is reached only through the injected bridge (insert at the caret, replace in place, toasts).
 */
import type { ChartElement } from '../model/slide-model';
import type { DocCanvasBridge, GraphicEditTarget } from '../../host/bridges/doc-canvas-bridge';
import type { SideSheetController } from '../../spreadsheet/side-sheet';
import { diagramSummary } from './canvas-alt-text';
import { chartSpecOf } from './canvas-editor';
import { openChartMode, DIAGRAM_CHART_KINDS } from './canvas-chart-mode';
import { graphicSpecToChart, hasChartData } from './canvas-chart-spec';
import { DEFAULT_RATIO_ID } from './canvas-presets';
import { createCanvasPane, type CanvasPane } from './canvas-pane';
import { renderCanvasPng } from './canvas-render';
import { CanvasSession } from './canvas-session';
import { graphicSpecToDeck } from './canvas-spec';

export interface DocCanvasHost {
  getContainer(): HTMLElement | null;
  getBridge(): DocCanvasBridge | null;
  t(key: string, params?: Record<string, string | number>): string;
  notify(message: string): void;
}

export interface DocCanvasController {
  /** New diagram at the document caret. */
  openDiagram(): void;
  /** New chart at the document caret. */
  openChart(): void;
  /** Re-edit the selected diagram or chart picture. */
  editSelected(): void;
  isOpen(): boolean;
  close(): void;
}

interface DiagramState {
  pane: CanvasPane;
  session: CanvasSession;
  target: GraphicEditTarget | null;
  /** the document the pane was opened for (doc-07) */
  token: string | null;
  sheet: SideSheetController | null;
  busy: boolean;
}

export function createDocCanvasController(host: DocCanvasHost): DocCanvasController {
  const { t, notify } = host;
  let diagram: DiagramState | null = null;
  let standaloneSheet: SideSheetController | null = null;

  const isOpen = (): boolean => diagram !== null || (standaloneSheet?.isOpen() ?? false);

  const prepare = (): { bridge: DocCanvasBridge; container: HTMLElement } | null => {
    const bridge = host.getBridge();
    const container = host.getContainer();
    if (!bridge || !container) return null;
    if (!bridge.hasDocument()) {
      notify(t('hop.docCanvas.toast.noDocument'));
      return null;
    }
    return { bridge, container };
  };

  /** Apply goes to the document the pane was opened for; another document gets a notice instead (doc-07). */
  const sameDocument = (bridge: DocCanvasBridge, token: string | null): boolean => {
    if (bridge.documentToken() === token) return true;
    notify(t('hop.docInsertNotices.otherDocument'));
    return false;
  };

  const busy = (): void => {
    notify(t('hop.docCanvas.toast.paneBusy'));
    diagram?.pane.focus();
    standaloneSheet?.focus();
  };

  function closeDiagram(): void {
    const state = diagram;
    diagram = null;
    state?.sheet?.destroy();
    state?.pane.destroy();
  }

  /** keyboard focus goes back to the page, so typing continues where the user left off (doc-02) */
  const restoreFocus = (): void => host.getBridge()?.focusEditor();

  function closeAndRestoreFocus(): void {
    closeDiagram();
    restoreFocus();
  }

  function requestClose(): void {
    const state = diagram;
    if (!state) return;
    if (state.session.isDirty()) state.pane.askDiscard(closeAndRestoreFocus);
    else closeAndRestoreFocus();
  }

  async function apply(state: DiagramState, bridge: DocCanvasBridge): Promise<void> {
    if (state.busy || state.session.isEmpty()) return;
    if (!sameDocument(bridge, state.token)) return;
    (document.activeElement as HTMLElement | null)?.blur?.();
    state.busy = true;
    state.pane.setBusy(true);
    try {
      const rendered = await renderCanvasPng(state.session);
      const outcome = bridge.commitGraphic({
        png: rendered.bytes,
        widthPx: rendered.logicalWidth,
        heightPx: rendered.logicalHeight,
        spec: state.session.toSpec(),
        summary: diagramSummary(t('hop.docCanvas.alt.diagram'), state.session.elements),
        target: state.target,
      });
      if (outcome.ok) {
        state.session.markClean();
        if (diagram === state) closeDiagram();
        restoreFocus();
      }
    } catch {
      notify(t('hop.docCanvas.toast.renderFailed'));
    } finally {
      state.busy = false;
      if (diagram === state) state.pane.setBusy(false);
    }
  }

  function chartInsideDiagram(state: DiagramState, existing: ChartElement | null): void {
    if (state.sheet?.isOpen()) return;
    const container = host.getContainer();
    if (!container) return;
    state.pane.setHidden(true);
    state.sheet = openChartMode({
      container,
      initial: existing ? chartSpecOf(existing) : undefined,
      kinds: DIAGRAM_CHART_KINDS,
      title: t(existing ? 'hop.docCanvas.chart.titleEdit' : 'hop.docCanvas.chart.title'),
      applyLabel: t(existing ? 'hop.docCanvas.chart.applyEdit' : 'hop.docCanvas.chart.applyDiagram'),
      onApply(spec) {
        if (!hasChartData(spec)) {
          notify(t('hop.docCanvas.toast.chartEmpty'));
          return false;
        }
        const editor = state.pane.editor;
        return existing ? editor.updateChart(existing.id, spec) || true : editor.addChart(spec);
      },
      onClose() {
        state.sheet = null;
        if (diagram !== state) return;
        state.pane.setHidden(false);
        state.pane.refresh();
        state.pane.focus();
      },
    });
  }

  function openPane(session: CanvasSession, target: GraphicEditTarget | null, bridge: DocCanvasBridge, container: HTMLElement): void {
    let state: DiagramState | null = null;
    const pane = createCanvasPane({
      container,
      session,
      mode: target ? 'edit' : 'insert',
      t,
      notify,
      requestChart: (existing) => state && chartInsideDiagram(state, existing),
      onApply: () => state && void apply(state, bridge),
      onClose: requestClose,
    });
    state = { pane, session, target, token: bridge.documentToken(), sheet: null, busy: false };
    diagram = state;
    pane.focus();
  }

  function openChartSheet(bridge: DocCanvasBridge, container: HTMLElement, target: GraphicEditTarget | null): void {
    const chart = target ? graphicSpecToChart(target.spec) : null;
    if (target && !chart) {
      notify(t('hop.docCanvas.toast.nothingToEdit'));
      return;
    }
    const token = bridge.documentToken();
    standaloneSheet = openChartMode({
      container,
      initial: chart ?? undefined,
      title: t(target ? 'hop.docCanvas.chart.titleEdit' : 'hop.docCanvas.chart.title'),
      applyLabel: t(target ? 'hop.docCanvas.chart.applyEdit' : 'hop.docCanvas.chart.applyDoc'),
      onApply: async (spec) => sameDocument(bridge, token) && (await bridge.commitChart(spec, target)).ok,
      onClose: () => {
        standaloneSheet = null;
        restoreFocus();
      },
    });
  }

  function openFor(target: GraphicEditTarget | null, kind: 'diagram' | 'chart'): void {
    const ready = prepare();
    if (!ready) return;
    if (isOpen()) return busy();
    if (kind === 'chart') return openChartSheet(ready.bridge, ready.container, target);
    const deck = target ? graphicSpecToDeck(target.spec) : null;
    if (target && !deck) return notify(t('hop.docCanvas.toast.nothingToEdit'));
    openPane(deck ? new CanvasSession(deck) : CanvasSession.blank(DEFAULT_RATIO_ID), target, ready.bridge, ready.container);
  }

  return {
    openDiagram() {
      if (diagram) return diagram.pane.focus();
      openFor(null, 'diagram');
    },
    openChart() {
      if (standaloneSheet?.isOpen()) return standaloneSheet.focus();
      openFor(null, 'chart');
    },
    editSelected() {
      const bridge = host.getBridge();
      const target = bridge?.readEditTarget() ?? null;
      if (!target) return notify(t('hop.docCanvas.toast.nothingToEdit'));
      openFor(target, target.spec.kind === 'chart' ? 'chart' : 'diagram');
    },
    isOpen,
    close() {
      standaloneSheet?.destroy();
      standaloneSheet = null;
      closeDiagram();
    },
  };
}
