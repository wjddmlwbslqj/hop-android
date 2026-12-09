/**
 * HOP Slides workspace host: composes state, edit/format/files modules, panels and the ribbon/canvas/inspector widgets.
 * Behavior lives in the slide-host-*.ts modules; this file only builds the DOM skeleton and wires them together.
 */
import { getLocale, t } from '../../hop-i18n';
import { findSlideById } from '../model/slide-edit-ops';
import { createSampleDeck } from '../model/sample-decks';
import { createSlideCanvas } from './slide-canvas';
import { createSlideCommandRunner } from './slide-host-commands';
import { createSlideEdit } from './slide-host-edit';
import { createSlideFiles } from './slide-host-files';
import { createSlideFormat } from './slide-host-format';
import { createSlidePolish } from './slide-host-polish';
import { createSlidePrint } from './slide-host-print';
import { attachSlideKeys } from './slide-host-keys';
import { createSlideSheetLink } from './slide-host-sheet';
import { createNotesBar } from './slide-host-notes';
import { createSlidePanels, type SlideViewState } from './slide-host-panels';
import { createPresenterControl } from './slide-host-present';
import { createSlideHostState } from './slide-host-state';
import { createSlideSync } from './slide-host-sync';
import type { PresentationHostController, PresentationHostOptions } from './slide-host-types';
import { buildInspectorCallbacks, buildRibbonCallbacks, type SlideWiringDeps } from './slide-host-wiring';
import { createSlideInspector } from './slide-inspector';
import { createSlideRibbon } from './slide-ribbon';
import { createSlideTools } from './slide-host-tools';
import { createSlideInsights } from './slide-host-insights';
import { createSlideViewModes } from './slide-view-modes';

export type { PresentationHostController, PresentationHostOptions } from './slide-host-types';

export function mountPresentationHost(options: PresentationHostOptions): PresentationHostController {
  const lang = (): 'ko' | 'en' => (getLocale() === 'en' ? 'en' : 'ko');
  const state = createSlideHostState(createSampleDeck('pitch', lang()));
  const view: SlideViewState = { sorterOpen: false, gridOn: false, inspectorOpen: window.innerWidth >= 960, zoomScale: 1 };
  let visible = false;

  const studioRoot = () => options.studioRoot ?? document.getElementById('studio-root');
  const root = document.createElement('section');
  root.id = 'hop-slide-workspace';
  root.className = 'hop-sl-workspace';
  root.hidden = true;
  root.setAttribute('aria-label', t('hop.slides.title'));

  // The modules below only call `sync` from event handlers, long after `syncApi` is assigned (end of this function).
  const sync = () => syncApi.syncAll();
  const edit = createSlideEdit({ state, lang, sync });
  const format = createSlideFormat(state, sync);
  const files = createSlideFiles({ state, lang, show: () => api.show(), sync, options });
  const panels = createSlidePanels({ state, edit, view, sync });
  const notes = createNotesBar(state);
  const presenter = createPresenterControl(state, sync);
  const polish = createSlidePolish({
    state, sync,
    syncChrome: () => syncApi.syncChrome(),
    isActive: () => visible && !presenter.isOpen(),
    suspendEditor: () => canvasCtrl.suspendInlineEdit(),
  });

  const printer = createSlidePrint({ state, options, isActive: () => visible && !presenter.isOpen() });

  const canvasCtrl = createSlideCanvas({
    onSelect: (id) => { state.setSelectedId(id); syncApi.syncChrome(); },
    onBeforeMutate: state.beforeMutate,
    onMutated: () => sync(),
    onEditTable: (id, cell) => { sheetLink.openTable(id, cell ? { focus: cell } : undefined); },
    onEditChart: (id) => { sheetLink.openChart(id); },
    onToolPointer: polish.onToolPointer,
  });

  const undo = () => { if (state.undo()) sync(); };
  const redo = () => { if (state.redo()) sync(); };
  // the presenter takes the screen (and the speakers): stop reading aloud and close the dialogs first
  const present = (fromCurrent: boolean) => { insights.stopAll(); presenter.launch(fromCurrent); };
  const wiring: SlideWiringDeps = {
    state, edit, format, files, view, options, sync, undo, redo,
    present,
    startInlineEdit: (id) => canvasCtrl.startInlineEdit(id),
    openTable: (id) => sheetLink.openTable(id),
    openChart: (id, chartType) => sheetLink.openChart(id, chartType),
    editInSheet: (id) => sheetLink.editInSheet(id),
    importSheetTable: () => sheetLink.importSheetTable(),
    importSheetChart: () => sheetLink.importSheetChart(),
  };
  const tools = createSlideTools({
    state, edit, lang, notes, undo, redo,
    view,
    sync: () => syncApi.syncAll(),
    canvasElement: canvasCtrl.element,
    isActive: () => visible && !presenter.isOpen(),
  });
  const insights = createSlideInsights({
    state, view, notes,
    sync: () => syncApi.syncAll(),
    canvasElement: canvasCtrl.element,
  });
  const viewModes = createSlideViewModes({
    root,
    studioRoot,
    isVisible: () => visible,
    isPresenterOpen: presenter.isOpen,
    isFindOpen: () => tools.controller.isFindOpen(),
    closeFind: () => tools.controller.closeFind(),
    focusCanvas: () => canvasCtrl.element.focus({ preventScroll: true }),
  });
  const inspectorCtrl = createSlideInspector({ ...buildInspectorCallbacks(wiring), ...polish.inspector });
  const ribbon = createSlideRibbon({
    ...buildRibbonCallbacks(wiring),
    ...tools.ribbon,
    ...insights.ribbon,
    ...polish.ribbon,
    ...printer.ribbon,
    onToggleDarkMode: () => { viewModes.toggleDark(); },
    onToggleFocusMode: () => { viewModes.toggleFocus(); },
  });
  viewModes.onChange((state) => ribbon.syncViewModes(state));
  const runCommand = createSlideCommandRunner({
    ...wiring,
    tools: { toggleOutline: () => tools.controller.toggleOutline(), openFind: (opts) => tools.controller.openFind(opts) },
    insights: insights.controller,
    polish,
    print: printer,
    viewModes,
  });
  const syncApi = createSlideSync({
    state, view, panels, notes, ribbon,
    canvas: canvasCtrl,
    inspector: inspectorCtrl,
    onStatusMessage: options.onStatusMessage,
    polish,
  });

  const centerCol = document.createElement('div');
  centerCol.className = 'hop-sl-center';
  centerCol.append(canvasCtrl.element, panels.sorterPane, notes.element);
  const mainRow = document.createElement('div');
  mainRow.className = 'hop-sl-main';
  mainRow.append(panels.filmstrip, centerCol, inspectorCtrl.element);
  root.append(ribbon.element, mainRow, panels.statusBar);
  root.prepend(viewModes.exitBar);
  studioRoot()?.appendChild(root);
  tools.mount({ root, mainRow, centerCol });
  insights.mount({ root, statusBar: panels.statusBar });
  polish.mount({ root, statusBar: panels.statusBar });
  printer.mount();

  const sheetLink = createSlideSheetLink({
    state, edit, lang, sync,
    goToSlide: (slideId) => api.goToSlide(slideId),
    isVisible: () => visible,
    container: mainRow,
    layoutTarget: canvasCtrl.element,
    options,
  });

  const detachKeys = attachSlideKeys({
    state, edit, undo, redo, present,
    startInlineEdit: (id) => canvasCtrl.startInlineEdit(id),
    isActive: () => visible && !presenter.isOpen(),
  });
  const onResize = () => { if (visible) sync(); };
  window.addEventListener('resize', onResize);

  const api: PresentationHostController = {
    element: root,
    isVisible: () => visible,
    show() {
      visible = true;
      sheetLink.markEngaged();
      root.hidden = false;
      const sr = studioRoot();
      if (sr) sr.dataset.appMode = 'presentation';
      sync();
    },
    hide() {
      visible = false;
      root.hidden = true;
      insights.stopAll();
      polish.cancelPainter();
      presenter.close();
      viewModes.onHide();
      const sr = studioRoot();
      if (sr && sr.dataset.appMode === 'presentation') sr.dataset.appMode = 'document';
    },
    openBlank: files.openBlank,
    openSample: files.openSample,
    openFileBytes: files.openFileBytes,
    getDeck: state.getDeck,
    exportPptxBytes: files.exportPptxBytes,
    getSelection: state.getSelection,
    isDirty: state.isDirty,
    markClean: state.markClean,
    openDeck: files.openDeck,
    runCommand,
    getFormatState: polish.formatState,
    onChange: state.onChange,
    goToSlide(slideId) {
      const found = findSlideById(state.getDeck(), slideId);
      if (!found) return false;
      view.sorterOpen = false;
      state.setActiveSlide(found.index);
      sync();
      return true;
    },
    addElement: (slideId, element) => edit.addElementTo(slideId, element),
    replaceElement: (slideId, elementId, patch) => edit.replaceElement(slideId, elementId, patch),
    openTableEditor: (elementId) => sheetLink.openTable(elementId),
    openChartEditor: (elementId) => sheetLink.openChart(elementId),
    closeSideSheet: sheetLink.closeSideSheet,
    isSideSheetOpen: sheetLink.isSideSheetOpen,
    importSheetTable: () => sheetLink.importSheetTable(),
    importSheetChart: () => sheetLink.importSheetChart(),
    ensureUserDeck: sheetLink.ensureUserDeck,
    insertBlankSlide: () => {
      edit.insertSlide('blank');
      state.joinNextMutation(); // the element placed next on it is the same undo step (jr-16)
      return true;
    },
    ...tools.controller,
    ...insights.controller,
    setDarkMode: viewModes.setDark,
    isDarkMode: viewModes.isDark,
    setFocusMode: viewModes.setFocus,
    isFocusMode: viewModes.isFocus,
    onViewModeChange: viewModes.onChange,
    destroy() {
      viewModes.destroy();
      sheetLink.destroy();
      insights.destroy();
      tools.destroy();
      polish.destroy();
      printer.destroy();
      detachKeys();
      window.removeEventListener('resize', onResize);
      presenter.close();
      canvasCtrl.destroy();
      inspectorCtrl.destroy();
      ribbon.destroy();
      notes.destroy();
      panels.destroy();
      root.remove();
    },
  };
  // Same convention as main.ts (`__wasm`, `__inputHandler`, ...): e2e-only handle, absent from production builds.
  if (import.meta.env.DEV) (window as unknown as { __slideHost?: PresentationHostController }).__slideHost = api;
  return api;
}
