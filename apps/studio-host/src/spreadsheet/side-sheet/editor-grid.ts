/** Callbacks that connect a `SheetGrid` to the side sheet's editor state. */
import type { GridViewportCallbacks } from '../ui/sheet-grid';
import { keyMovement } from './editor-math';
import type { SheetEditorState } from './editor-state';

export interface GridHost {
  readonly state: SheetEditorState;
  refresh(scrollIntoView?: boolean): void;
  focusCellEditor(): void;
  mirrorEditText(text: string): void;
  undo(): void;
  redo(): void;
}

/** Keyboard commands of the grid. Returns true when the key was handled (the grid then prevents default). */
export function handleGridKey(host: GridHost, event: KeyboardEvent): boolean {
  const { state } = host;
  const mod = event.ctrlKey || event.metaKey;
  const key = event.key.toLowerCase();
  if (mod && key === 'z') {
    if (event.shiftKey) host.redo();
    else host.undo();
    return true;
  }
  if (mod && key === 'y') {
    host.redo();
    return true;
  }
  if (mod && key === 'a') {
    state.select({ row: 0, col: 0 }, { row: state.bounds.rows - 1, col: state.bounds.cols - 1 });
    host.refresh();
    return true;
  }
  if (event.key === 'F2') {
    state.beginEdit();
    host.refresh();
    host.focusCellEditor();
    return true;
  }
  if (event.key === 'Delete' || event.key === 'Backspace') {
    state.clearSelection();
    host.refresh();
    return true;
  }
  const move = keyMovement(event.key, event.shiftKey);
  if (!move) return false;
  state.move(move.dr, move.dc, move.extend);
  host.refresh(true);
  return true;
}

function selectionCallbacks(host: GridHost): Pick<GridViewportCallbacks, 'getActiveCell' | 'getSelection' | 'onSelect'> {
  const { state } = host;
  return {
    getActiveCell: () => state.active,
    getSelection: () => state.range(),
    onSelect: (active, anchor) => {
      state.select(active, anchor);
      host.refresh();
    },
  };
}

function editCallbacks(host: GridHost): Pick<GridViewportCallbacks, 'isEditing' | 'getEditText' | 'onStartEdit' | 'onEditInput' | 'onCommitEdit' | 'onCancelEdit'> {
  const { state } = host;
  return {
    isEditing: () => state.editing,
    getEditText: () => state.editText,
    onStartEdit: (row, col, initialText) => {
      state.select({ row, col }, { row, col });
      state.beginEdit(initialText);
      host.refresh();
      host.focusCellEditor();
    },
    onEditInput: (text) => {
      state.editText = text;
      host.mirrorEditText(text);
    },
    onCommitEdit: (dr, dc) => {
      state.commitEdit(dr, dc);
      host.refresh(true);
    },
    onCancelEdit: () => {
      state.cancelEdit();
      host.refresh();
    },
  };
}

function structureCallbacks(host: GridHost): Pick<GridViewportCallbacks, 'onAutoFill' | 'onResizeCol' | 'onResizeRow'> {
  const { state } = host;
  return {
    onAutoFill: (source, target) => {
      state.autoFill(source, target);
      host.refresh();
    },
    onResizeCol: (col, width) => {
      state.sheet.colWidths[col] = width;
      host.refresh();
    },
    onResizeRow: (row, height) => {
      state.sheet.rowHeights[row] = height;
      host.refresh();
    },
  };
}

export function buildGridCallbacks(idPrefix: string, host: GridHost): GridViewportCallbacks {
  const { state } = host;
  return {
    idPrefix,
    showCharts: false,
    getGridBounds: () => state.bounds,
    getSheet: () => state.sheet,
    getSheetName: () => state.sheet.name,
    getShowFormulas: () => false,
    getZoom: () => 1,
    ...selectionCallbacks(host),
    ...editCallbacks(host),
    ...structureCallbacks(host),
    onFilterColumnChange: () => undefined,
    onKeyCommand: (event) => handleGridKey(host, event),
    onMutateChart: () => undefined,
    onDeleteChart: () => undefined,
  };
}
