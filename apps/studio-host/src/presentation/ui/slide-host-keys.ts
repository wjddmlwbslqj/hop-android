/**
 * Window keyboard shortcuts of the slide workspace (F5, F2, undo/redo, copy/paste, Delete).
 * Keys typed into text fields, contenteditable hosts, ARIA text boxes or the side sheet (`.hop-ts-pane`) belong to
 * those controls and never reach the deck (see slide-key-guard.ts).
 */
import type { SlideEdit } from './slide-host-edit';
import type { SlideHostState } from './slide-host-state';
import { isComposingKeyEvent, isSlideModalOpen, shouldIgnoreKeyTarget, type KeyTargetLike } from './slide-key-guard';

export interface SlideKeysDeps {
  state: SlideHostState;
  edit: Pick<SlideEdit, 'copySelected' | 'pasteClipboard' | 'deleteSelected'>;
  /** workspace visible and no presenter open */
  isActive: () => boolean;
  undo: () => void;
  redo: () => void;
  present: (fromCurrent: boolean) => void;
  /** F2: edit the selected element in place (text, shape, table cell); a chart opens in the side sheet */
  startInlineEdit: (elementId: string) => void;
}

/** Register the handler on `window`; returns the detach function. */
export function attachSlideKeys(deps: SlideKeysDeps): () => void {
  const { state, edit } = deps;

  const onKeyDown = (e: KeyboardEvent) => {
    if (!deps.isActive() || isSlideModalOpen(document)) return;
    if (shouldIgnoreKeyTarget(e.target as KeyTargetLike | null) || isComposingKeyEvent(e)) return;
    const mod = e.ctrlKey || e.metaKey;
    const key = e.key.toLowerCase();
    if (e.key === 'F5') {
      e.preventDefault();
      deps.present(e.shiftKey);
    } else if (e.key === 'F2' && !mod && !e.altKey && state.getSelectedId()) {
      e.preventDefault();
      deps.startInlineEdit(state.getSelectedId() as string);
    } else if (mod && key === 'z') {
      e.preventDefault();
      deps.undo();
    } else if (mod && key === 'y') {
      e.preventDefault();
      deps.redo();
    } else if (mod && key === 'c') {
      edit.copySelected();
    } else if (mod && key === 'v') {
      if (edit.pasteClipboard()) e.preventDefault();
    } else if ((e.key === 'Delete' || e.key === 'Backspace') && state.getSelectedId()) {
      e.preventDefault();
      edit.deleteSelected();
    }
  };

  window.addEventListener('keydown', onKeyDown);
  return () => window.removeEventListener('keydown', onKeyDown);
}
