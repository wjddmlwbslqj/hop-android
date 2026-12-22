import { isLetterKey, isWorkspaceKeyOwned } from '../../command/workspace-key-owners';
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

/** Where the workspace shortcuts listen: the window, gated on the sheet workspace being shown. */
export interface WorkspaceKeyScope {
  win: Window;
  isActive: () => boolean;
}

function workspaceKey(e: KeyboardEvent, scope: WorkspaceKeyScope): boolean {
  if (!scope.isActive() || e.defaultPrevented || e.isComposing || e.keyCode === 229) return false;
  return (e.ctrlKey || e.metaKey) && !e.altKey;
}

function listen(scope: WorkspaceKeyScope, onKeyDown: (e: KeyboardEvent) => void): () => void {
  scope.win.addEventListener('keydown', onKeyDown);
  return () => scope.win.removeEventListener('keydown', onKeyDown);
}

/**
 * Ctrl/Cmd+F (find) and Ctrl/Cmd+H (replace) wherever focus sits while the sheet workspace is shown (also after a
 * menu click left it on the body): the global shortcut layer leaves them alone in the sheet workspace. Dialogs keep
 * their own keys; IME composition is never intercepted.
 */
export function bindFindShortcuts(scope: WorkspaceKeyScope, getFind: () => FindBarController | undefined): () => void {
  return listen(scope, (e) => {
    if (!workspaceKey(e, scope) || e.shiftKey || isWorkspaceKeyOwned(e.target)) return;
    const replace = isLetterKey(e, 'h');
    if (!replace && !isLetterKey(e, 'f')) return;
    e.preventDefault();
    getFind()?.open({ replace });
  });
}

/**
 * Ctrl/Cmd+P prints the sheet and Ctrl/Cmd+Shift+P the selection, wherever focus sits while the sheet workspace is
 * shown. The browser's own print would print the whole app window, so inside a dialog the key is only swallowed.
 */
export function bindPrintShortcut(scope: WorkspaceKeyScope, print: (scope: 'sheet' | 'selection') => void): () => void {
  return listen(scope, (e) => {
    if (!workspaceKey(e, scope) || !isLetterKey(e, 'p')) return;
    e.preventDefault();
    if (!isWorkspaceKeyOwned(e.target)) print(e.shiftKey ? 'selection' : 'sheet');
  });
}
