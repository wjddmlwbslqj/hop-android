/**
 * The shared side sheet (spreadsheet instance) mounted inside the slide workspace.
 *
 * One pane at a time, appended to `.hop-sl-main` next to the inspector. A session is either NEW (insert a table /
 * chart on the current slide) or BOUND to an element id (edit its data in place). The element is never held by
 * reference: undo replaces the deck, so every apply re-resolves it by id (see slide-side-sheet-apply.ts).
 *
 * Opening another editor while the open one holds user edits is refused with a toast instead of dropping the edits.
 */
import { showToast } from '@/upstream/ui';
import type { ChartKind } from '../../charts/chart-spec';
import {
  createSideSheetController,
  type SideSheetController,
} from '../../spreadsheet/side-sheet';
import { snapshotFromTableElement } from '../io/table-import';
import { t } from '../../hop-i18n';
import { chartSpecFromElement, findElementInDeck, themeChartPalette } from '../model/slide-sheet-link';
import { getSlideTheme } from '../model/themes';
import type { TableElement } from '../model/slide-model';
import { createSheetApplier } from './slide-side-sheet-apply';
import {
  chartSessionLabels,
  SLIDE_SIDE_SHEET_ID_PREFIX,
  SLIDE_SIDE_SHEET_PANE_ID,
  SLIDE_TABLE_FEATURES,
  slideTablePalette,
  tableLabels,
} from './slide-side-sheet-options';
import { trackSideSheetFocus } from './slide-side-sheet-focus';
import { watchLayout, watchUserEdits } from './slide-side-sheet-watch';
import type { SlideEdit } from './slide-host-edit';
import type { SlideHostState } from './slide-host-state';

export interface SlideSideSheetDeps {
  /** `.hop-sl-main`: the pane becomes its last child */
  container: HTMLElement;
  /** the canvas viewport: re-measured when the pane opens, closes or is resized */
  layoutTarget: HTMLElement;
  state: Pick<SlideHostState, 'getDeck' | 'getSlide' | 'onChange' | 'canUndo' | 'canRedo'>;
  edit: Pick<SlideEdit, 'addElementTo' | 'replaceElement'>;
  lang: () => 'ko' | 'en';
  goToSlide(slideId: string): boolean;
  /** select the element on its slide (canvas + inspector) */
  select(elementId: string): void;
  /** the canvas has to measure its viewport again */
  relayout(): void;
  notify?: (message: string) => void;
}

export interface TableSessionOptions {
  /** active cell when editing an existing table (double-clicked cell) */
  focus?: { row: number; col: number };
  /** setup defaults of a NEW table */
  size?: { rows: number; cols: number };
}

export interface SlideSideSheet {
  /** `elementId` = edit that table, absent = insert a new one. False when it cannot open. */
  openTable(elementId?: string, options?: TableSessionOptions): boolean;
  openChart(elementId?: string, kind?: ChartKind): boolean;
  close(): void;
  isOpen(): boolean;
  destroy(): void;
}

interface Session {
  controller: SideSheetController;
  mode: 'table' | 'chart';
  elementId: string | null;
  edited: () => boolean;
  stop: () => void;
  /** focus back to the opener (jr-13) */
  restoreFocus: () => void;
}

type Claim = 'same' | 'free' | 'blocked';

const DEFAULT_TABLE_SIZE = { rows: 4, cols: 3 };

export function createSlideSideSheet(deps: SlideSideSheetDeps): SlideSideSheet {
  const notify = deps.notify ?? ((message: string) => showToast({ message }));
  const applier = createSheetApplier({ state: deps.state, edit: deps.edit, lang: deps.lang, notify });
  const theme = () => getSlideTheme(deps.state.getDeck().themeId);
  let session: Session | null = null;
  let pendingLayout = 0;

  const relayoutSoon = () => {
    if (pendingLayout) return;
    pendingLayout = window.requestAnimationFrame(() => {
      pendingLayout = 0;
      deps.relayout();
    });
  };

  const claim = (mode: Session['mode'], elementId: string | null): Claim => {
    if (!session) return 'free';
    if (session.mode === mode && session.elementId === elementId) return 'same';
    if (session.edited()) return 'blocked';
    session.controller.close('cancel');
    return 'free';
  };

  /** Bring the bound element into view: its slide, its selection. */
  const reveal = (elementId: string): void => {
    const hit = findElementInDeck(deps.state.getDeck(), elementId);
    if (!hit) return;
    if (hit.slideId !== deps.state.getSlide().id) deps.goToSlide(hit.slideId);
    deps.select(elementId);
  };

  const begin = (mode: Session['mode'], elementId: string | null, controller: SideSheetController): void => {
    const edits = watchUserEdits(controller.element);
    const layout = watchLayout(deps.layoutTarget, relayoutSoon);
    const focus = trackSideSheetFocus({
      pane: controller.element,
      isEdited: edits.hasEdits,
      close: () => controller.close('cancel'),
      fallback: deps.layoutTarget,
    });
    session = {
      controller,
      mode,
      elementId,
      edited: edits.hasEdits,
      stop: () => { edits.stop(); layout.stop(); focus.stop(); },
      restoreFocus: focus.restore,
    };
    relayoutSoon();
  };

  const finish = (): void => {
    session?.stop();
    session?.restoreFocus();
    session = null;
    relayoutSoon();
  };

  /** A deck swapped in by open / new (not by undo or redo: those leave history behind) ends every session. */
  const stopDeckListener = deps.state.onChange((change) => {
    if (change.reason === 'deck' && session && !deps.state.canUndo() && !deps.state.canRedo()) session.controller.close('cancel');
  });

  const refuse = (): false => {
    notify(t('hop.slideSheetLink.finishCurrent'));
    return false;
  };

  const api: SlideSideSheet = {
    openTable(elementId, options = {}) {
      const hit = elementId ? findElementInDeck(deps.state.getDeck(), elementId) : null;
      if (elementId && hit?.element.kind !== 'table') return false;
      const verdict = claim('table', elementId ?? null);
      if (verdict === 'blocked') return refuse();
      if (verdict === 'same') {
        session?.controller.focus();
        return true;
      }
      if (elementId) reveal(elementId);
      const table = hit ? (hit.element as TableElement) : null;
      const size = options.size ?? DEFAULT_TABLE_SIZE;
      const controller = createSideSheetController({
        container: deps.container,
        idPrefix: SLIDE_SIDE_SHEET_ID_PREFIX,
        paneId: SLIDE_SIDE_SHEET_PANE_ID,
        mode: 'table',
        ...(table ? { initialData: snapshotFromTableElement(table) } : {}),
        labels: tableLabels(Boolean(table)),
        features: SLIDE_TABLE_FEATURES,
        table: {
          defaults: { rows: size.rows, cols: size.cols, headerRow: true, totalRow: false },
          palette: slideTablePalette(theme()),
          ...(table ? { headerRow: table.headerRow !== false } : {}),
        },
        ...(options.focus ? { focus: options.focus } : {}),
        onApply: (result) => applier.applyTable(result, elementId ?? null),
        onClose: finish,
      });
      begin('table', elementId ?? null, controller);
      return true;
    },

    openChart(elementId, kind = 'column') {
      const hit = elementId ? findElementInDeck(deps.state.getDeck(), elementId) : null;
      if (elementId && hit?.element.kind !== 'chart') return false;
      const verdict = claim('chart', elementId ?? null);
      if (verdict === 'blocked') return refuse();
      if (verdict === 'same') {
        session?.controller.focus();
        return true;
      }
      if (elementId) reveal(elementId);
      const chart = hit?.element.kind === 'chart' ? hit.element : null;
      const controller = createSideSheetController({
        container: deps.container,
        idPrefix: SLIDE_SIDE_SHEET_ID_PREFIX,
        paneId: SLIDE_SIDE_SHEET_PANE_ID,
        mode: 'chart',
        ...(chart ? { initialData: chartSpecFromElement(chart) } : {}),
        labels: chartSessionLabels(Boolean(chart)),
        chart: {
          kind,
          palette: themeChartPalette(theme()),
          // the preview has the aspect of the chart on the slide: what the user sees is what the slide gets
          ...(chart ? { preview: { width: chart.w, height: chart.h } } : {}),
        },
        onApply: (result) => applier.applyChart(result, elementId ?? null),
        onClose: finish,
      });
      begin('chart', elementId ?? null, controller);
      return true;
    },

    close() {
      session?.controller.close('cancel');
    },
    isOpen: () => session !== null,
    destroy() {
      stopDeckListener();
      session?.controller.destroy();
      if (pendingLayout) window.cancelAnimationFrame(pendingLayout);
    },
  };
  return api;
}
