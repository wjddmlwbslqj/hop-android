import { detectDesktopPlatform } from '../../core/platform';
import { t } from '../../hop-i18n';
import { createSampleWorkbook } from '../engine/sample-workbooks';
import type { RangeCoord } from '../engine/cell-ref';
import type { Workbook } from '../engine/workbook-model';
import { createCardsController } from './sheet-cards-controller';
import { createCommandRunner, createRibbonCallbacks, type SheetActionSet } from './sheet-commands';
import { bindGridClipboard } from './sheet-clipboard-events';
import { createDataActions } from './sheet-data-actions';
import { createEditActions, type EditActions } from './sheet-edit-actions';
import { createFileActions } from './sheet-file-actions';
import { createFindBar } from './sheet-find-bar';
import { createFormulaBar } from './sheet-formula-bar';
import { SheetGrid } from './sheet-grid';
import { createGridCallbacks } from './sheet-grid-callbacks';
import { createSheetHostContext, selectionInfo, type SheetHostContext } from './sheet-host-context';
import type { SheetHostController, SheetHostOptions } from './sheet-host-types';
import { bindFindShortcuts, bindPrintShortcut } from './sheet-key-commands';
import { wantsKeypadByDefault, wireKeypad } from './sheet-keypad-wiring';
import { createSheetInsights } from './sheet-insights';
import { createSheetRibbon } from './sheet-ribbon';
import { createSheetStatusBar } from './sheet-status-bar';
import { installSync, observeGridResize } from './sheet-sync';
import { createToolActions } from './sheet-tools-actions';
import { createTransferActions } from './sheet-transfer';
import { createSheetViewModes } from './sheet-view-modes';

export type { SheetHostController, SheetHostOptions, SheetTableTransferPayload } from './sheet-host-types';

function createRoot(): HTMLElement {
  const root = document.createElement('section');
  root.id = 'hop-sheet-workspace';
  root.className = 'hop-sh-workspace';
  root.hidden = true;
  root.setAttribute('aria-label', t('hop.sheet.title'));
  return root;
}

/** Jump to another sheet before placing the cursor (used by find, Tell Me and the transfer hub). */
function selectCells(ctx: SheetHostContext, edit: EditActions, range: RangeCoord, sheetIndex: number | undefined): void {
  const { state } = ctx;
  if (sheetIndex !== undefined && state.workbook.sheets[sheetIndex]) state.workbook.activeSheetIndex = sheetIndex;
  if (state.editing) edit.commitActiveEdit(0, 0);
  state.active = { row: range.startRow, col: range.startCol };
  state.anchor = { row: range.endRow, col: range.endCol };
  state.selectedChartId = null;
  ctx.sync(true);
}

/**
 * Composition root of the spreadsheet workspace: builds the context, wires the parts together and
 * exposes `SheetHostController`. The behavior lives in the neighbouring `sheet-*` modules.
 */
export function mountSheetHost(options: SheetHostOptions): SheetHostController {
  const root = createRoot();
  const ctx = createSheetHostContext(options, root);
  installSync(ctx);

  const edit = createEditActions(ctx);
  const actions: SheetActionSet = {
    edit,
    data: createDataActions(ctx, edit),
    file: createFileActions(ctx),
    transfer: createTransferActions(ctx),
    tools: createToolActions(ctx),
  };

  const ribbon = createSheetRibbon(createRibbonCallbacks(ctx, actions));
  const formulaBar = createFormulaBar(ctx, edit);
  const find = createFindBar(ctx, edit);
  const cards = createCardsController(ctx);
  const status = createSheetStatusBar(ctx, edit);
  const grid = new SheetGrid(createGridCallbacks(ctx, edit, actions.data, actions.transfer));
  const keypad = wireKeypad(ctx, edit, formulaBar);
  const viewModes = createSheetViewModes(ctx);
  const insights = createSheetInsights(ctx, actions.tools.getStats);
  ctx.parts = { grid, ribbon, formulaBar, keypad, find, status, cards, viewModes, insights };

  const stage = document.createElement('div');
  stage.className = 'hop-sh-stage';
  stage.append(grid.scrollEl, cards.element);
  root.append(ribbon.element, formulaBar.element, find.element, stage, keypad.element, status.sheetBar, status.statusBar, viewModes.exitButton);
  insights.mount(root, status.sheetBar);
  ctx.studioRoot?.appendChild(root);

  const keyScope = { win: window, isActive: () => ctx.state.visible };
  const unbindFind = bindFindShortcuts(keyScope, () => ctx.parts.find);
  const unbindPrint = bindPrintShortcut(keyScope, (scope) => void actions.tools.print(scope));
  const unbindClipboard = bindGridClipboard(grid.scrollEl, actions.data.clipboard);
  const unobserveResize = observeGridResize(grid);
  const runCommand = createCommandRunner(ctx, actions);

  const show = () => {
    ctx.state.visible = true;
    root.hidden = false;
    if (ctx.studioRoot) ctx.studioRoot.dataset.appMode = 'spreadsheet';
    if (wantsKeypadByDefault(detectDesktopPlatform())) {
      keypad.toggle(true);
      formulaBar.keypadButton.classList.add('is-active');
    }
    ctx.sync(false);
    grid.scrollEl.focus({ preventScroll: true });
  };

  const hide = () => {
    // Focus mode tags the app root and hides the app's own menu bar: never leave it behind.
    viewModes.setFocus(false);
    insights.stopAll();
    ctx.state.visible = false;
    root.hidden = true;
    if (ctx.studioRoot && ctx.studioRoot.dataset.appMode === 'spreadsheet') ctx.studioRoot.dataset.appMode = 'document';
  };

  const open = (workbook: Workbook) => {
    ctx.loadWorkbook(workbook);
    show();
  };

  return {
    element: root,
    isVisible: () => ctx.state.visible,
    show,
    hide,
    openBlank: () => {
      options.onWorkbookReset?.();
      open(createSampleWorkbook('blank', ctx.lang()));
    },
    openSample: (id) => {
      options.onWorkbookReset?.();
      open(createSampleWorkbook(id, ctx.lang()));
    },
    async openFileBytes(bytes, fileName) {
      options.onWorkbookReset?.();
      open(await actions.file.readWorkbook(bytes, fileName));
      options.onStatusMessage?.(t('hop.sheet.openedFile', { name: fileName }));
    },
    getWorkbook: () => ctx.state.workbook,
    exportXlsxBytes: () => actions.file.exportXlsxBytes(),
    destroy() {
      unbindFind();
      unbindPrint();
      unbindClipboard();
      unobserveResize();
      viewModes.destroy();
      insights.destroy();
      find.destroy();
      grid.destroy();
      keypad.destroy();
      ribbon.destroy();
      root.remove();
    },
    getSelection: () => selectionInfo(ctx),
    focusCell: (row, col, opts) => selectCells(ctx, edit, { startRow: row, startCol: col, endRow: row, endCol: col }, opts?.sheetIndex),
    selectRange: (range, opts) => selectCells(ctx, edit, range, opts?.sheetIndex),
    runCommand,
    onChange: (listener) => ctx.addListener(listener),
    isDirty: () => ctx.isDirty(),
    markSaved: () => ctx.markSaved(),
    openFind: (opts) => find.open(opts),
    closeFind: () => find.close(),
    getTransferTable: (opts) => actions.transfer.getTransferTable(opts),
    getTransferChart: (opts) => actions.transfer.getTransferChart(opts),
    getSpeechUnits: (opts) => actions.tools.getSpeechUnits(opts),
    getStats: () => actions.tools.getStats(),
    setDarkMode: (enabled) => viewModes.setDark(enabled),
    isDarkMode: () => viewModes.isDark(),
    setFocusMode: (enabled) => viewModes.setFocus(enabled),
    isFocusMode: () => viewModes.isFocus(),
    onViewModeChange: (listener) => viewModes.onChange(listener),
    print: (scope) => actions.tools.print(scope),
    ...insights.controller,
  };
}
