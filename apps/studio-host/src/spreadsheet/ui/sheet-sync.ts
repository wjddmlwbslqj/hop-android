import { recalculateWorkbook } from '../engine/calc-engine';
import { getCell } from '../engine/workbook-model';
import { sheetConversionTarget } from './sheet-format-convert';
import type { SheetHostContext } from './sheet-host-context';
import type { SheetChangeKind } from './sheet-host-types';
import type { SheetGrid } from './sheet-grid';

/**
 * Installs `ctx.sync`: recalculate, repaint the grid (or the cards), refresh every bar and tell the
 * change listeners. Called after each mutation; `scrollIntoView` follows the cursor.
 */
export function installSync(ctx: SheetHostContext): void {
  let lastVersion = ctx.state.version;
  // The workbook revision whose values are already calculated; a pure cursor move does not change it.
  let calculated: { workbook: unknown; version: number } | null = null;

  ctx.sync = (scrollIntoView = false) => {
    const { state, parts } = ctx;
    // Cursor moves and tab switches (same workbook, same revision, no pending load) keep every value:
    // skip the O(cells) recalculation so arrow keys stay instant on large sheets (sh-01).
    const unchanged = calculated?.workbook === state.workbook && calculated.version === state.version && state.pendingChange === null;
    if (!unchanged) {
      recalculateWorkbook(state.workbook);
      calculated = { workbook: state.workbook, version: state.version };
    }
    if (state.selectedChartId && !ctx.sheet().charts.some((chart) => chart.id === state.selectedChartId)) {
      state.selectedChartId = null;
    }
    // Lazy: the find bar re-searches only when the revision, sheet, query or options changed, and the
    // current match (the active cell) is untouched by unrelated syncs (sh-21).
    parts.find?.refresh();
    if (state.cardsOpen) {
      parts.cards?.render();
    } else {
      parts.grid?.render();
      if (scrollIntoView) parts.grid?.scrollActiveIntoView();
    }
    parts.formulaBar?.sync();
    parts.status?.syncTabs();
    parts.status?.syncStatus();
    parts.ribbon?.syncSelectionStyle(getCell(ctx.sheet(), state.active.row, state.active.col)?.style, {
      canUndo: ctx.history.canUndo(),
      canRedo: ctx.history.canRedo(),
      showFormulas: state.showFormulas,
      chartKind: state.chartKind,
      conversionTarget: sheetConversionTarget(ctx.state.workbook.title),
    });
    const kind: SheetChangeKind = state.pendingChange ?? (state.version !== lastVersion ? 'edit' : 'selection');
    state.pendingChange = null;
    lastVersion = state.version;
    ctx.emitChange(kind);
  };
}

/** The grid is virtualized: repaint when its box changes (find bar toggled, keypad, rotation). */
export function observeGridResize(grid: SheetGrid): () => void {
  if (typeof ResizeObserver === 'undefined') return () => undefined;
  let frame = 0;
  const observer = new ResizeObserver(() => {
    if (frame) return;
    frame = requestAnimationFrame(() => {
      frame = 0;
      grid.render();
    });
  });
  observer.observe(grid.scrollEl);
  return () => {
    observer.disconnect();
    if (frame) cancelAnimationFrame(frame);
  };
}
