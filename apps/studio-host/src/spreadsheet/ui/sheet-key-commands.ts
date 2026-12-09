import { getCell, setCellStyle } from '../engine/workbook-model';
import type { ChartOps } from './sheet-grid-callbacks';
import type { DataActions } from './sheet-data-actions';
import type { EditActions } from './sheet-edit-actions';
import type { FindBarController } from './sheet-find-bar';
import { createGridShortcuts } from './sheet-fill';
import type { SheetHostContext } from './sheet-host-context';

type KeyHandler = (e: KeyboardEvent) => boolean;

interface Step {
  dRow: number;
  dCol: number;
  extend: boolean;
}

/** Enter / Tab / arrows to a cursor move. Shift+Arrow extends the selection, Shift+Enter/Tab walks back. */
function stepFor(e: KeyboardEvent): Step | null {
  switch (e.key) {
    case 'ArrowUp':
      return { dRow: -1, dCol: 0, extend: e.shiftKey };
    case 'ArrowDown':
      return { dRow: 1, dCol: 0, extend: e.shiftKey };
    case 'ArrowLeft':
      return { dRow: 0, dCol: -1, extend: e.shiftKey };
    case 'ArrowRight':
      return { dRow: 0, dCol: 1, extend: e.shiftKey };
    case 'Enter':
      return { dRow: e.shiftKey ? -1 : 1, dCol: 0, extend: false };
    case 'Tab':
      return { dRow: 0, dCol: e.shiftKey ? -1 : 1, extend: false };
    default:
      return null;
  }
}

/** Keyboard commands of the grid (the grid calls this before its own type-to-edit fallback). */
export function createKeyHandler(
  ctx: SheetHostContext,
  edit: EditActions,
  data: DataActions,
  charts: ChartOps,
): KeyHandler {
  const toggle = (prop: 'bold' | 'italic') =>
    edit.applyToSelection((sheet, row, col) => setCellStyle(sheet, row, col, { [prop]: !getCell(sheet, row, col)?.style?.[prop] }));

  const grid = createGridShortcuts(ctx);
  // Ctrl/Cmd+C/X/V are NOT handled here: the native copy/cut/paste events carry the clipboard data
  // (sheet-clipboard-events.ts), which also works where the async Clipboard API is permission-gated.
  const modified = (e: KeyboardEvent): boolean => {
    if (e.altKey) return false;
    const key = e.key.toLowerCase();
    if (key === 'a' && !e.shiftKey) grid.selectAll();
    else if (key === 'd' && !e.shiftKey) grid.fill('down');
    else if (key === 'r' && !e.shiftKey) grid.fill('right');
    else if (key === 'z' && e.shiftKey) edit.redo();
    else if (key === 'z') edit.undo();
    else if (key === 'y') edit.redo();
    else if (key === 'b') toggle('bold');
    else if (key === 'i') toggle('italic');
    else if (e.key === '`') data.toggleShowFormulas();
    else return false;
    return true;
  };

  return (e) => {
    if ((e.ctrlKey || e.metaKey) && modified(e)) return true;
    if (e.key === 'F2') {
      edit.beginEdit();
      return true;
    }
    if (e.key === 'Delete' || e.key === 'Backspace') {
      // A selected chart object is what Delete means; otherwise it clears the cells.
      if (ctx.state.selectedChartId) charts.remove(ctx.state.selectedChartId);
      else data.clear('contents');
      return true;
    }
    const step = stepFor(e);
    if (!step) return false;
    edit.moveActive(step.dRow, step.dCol, step.extend);
    return true;
  };
}

/**
 * Ctrl/Cmd+F (find) and Ctrl/Cmd+H (replace) on the whole workspace, not only the grid: the global
 * shortcut layer leaves them alone in the sheet workspace. IME composition is never intercepted.
 */
export function bindFindShortcuts(root: HTMLElement, getFind: () => FindBarController | undefined): () => void {
  const onKeyDown = (e: KeyboardEvent) => {
    if (e.defaultPrevented || e.isComposing || e.keyCode === 229) return;
    if (!(e.ctrlKey || e.metaKey) || e.altKey || e.shiftKey) return;
    const key = e.key.toLowerCase();
    if (key !== 'f' && key !== 'h') return;
    e.preventDefault();
    getFind()?.open({ replace: key === 'h' });
  };
  root.addEventListener('keydown', onKeyDown);
  return () => root.removeEventListener('keydown', onKeyDown);
}

/**
 * Ctrl/Cmd+P prints the sheet (the page itself would print the whole app window otherwise), and
 * Ctrl/Cmd+Shift+P prints the selection. Bound on the workspace like find; IME composition and
 * keys already handled elsewhere are left alone.
 */
export function bindPrintShortcut(root: HTMLElement, print: (scope: 'sheet' | 'selection') => void): () => void {
  const onKeyDown = (e: KeyboardEvent) => {
    if (e.defaultPrevented || e.isComposing || e.keyCode === 229) return;
    if (!(e.ctrlKey || e.metaKey) || e.altKey || e.key.toLowerCase() !== 'p') return;
    e.preventDefault();
    print(e.shiftKey ? 'selection' : 'sheet');
  };
  root.addEventListener('keydown', onKeyDown);
  return () => root.removeEventListener('keydown', onKeyDown);
}
