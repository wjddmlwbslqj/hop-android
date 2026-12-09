/**
 * Keyboard and clipboard isolation of the side canvas pane (DOM glue).
 *
 * The pane root carries the class `hop-dc-pane`, which `classifyShortcutTarget` reads as a side pane, so the global
 * document shortcuts ignore it. Here the keys the pane acts on are also stopped before they bubble to window-level
 * listeners, and a press inside the pane focuses the pane itself (the slide canvas cancels pointer-down, which would
 * otherwise leave the focus, and so Delete and Ctrl+Z, in the document editor).
 */
import { paneHandlesKey } from '../../spreadsheet/side-sheet/shell';
import type { CanvasEditor } from './canvas-editor';
import { interpretCanvasKey } from './canvas-key-map';
import { imageFilesOf } from './canvas-media';

export interface CanvasKeysOptions {
  pane: HTMLElement;
  editor: CanvasEditor;
  /** closes an open popover; true when something was closed */
  closePopovers(): boolean;
  requestApply(): void;
  requestClose(): void;
}

const TEXT_INPUT_TYPES = new Set(['text', 'search', 'number', 'email', 'url', 'tel', 'password', 'color', 'range', 'date', 'time']);

function isTyping(target: EventTarget | null): boolean {
  const node = target as HTMLElement | null;
  if (!node || typeof node.tagName !== 'string') return false;
  const tag = node.tagName.toUpperCase();
  if (tag === 'TEXTAREA' || tag === 'SELECT') return true;
  if (tag === 'INPUT') return TEXT_INPUT_TYPES.has(((node as HTMLInputElement).type || 'text').toLowerCase());
  return node.isContentEditable === true;
}

function isControl(target: EventTarget | null): boolean {
  const node = target as HTMLElement | null;
  const tag = typeof node?.tagName === 'string' ? node.tagName.toUpperCase() : '';
  return tag === 'BUTTON' || tag === 'A' || tag === 'SUMMARY';
}

export function installCanvasKeys(options: CanvasKeysOptions): () => void {
  const { pane, editor } = options;

  const onKeyDown = (event: KeyboardEvent): void => {
    if (event.isComposing) {
      event.stopPropagation();
      return;
    }
    const action = interpretCanvasKey(event, { typing: isTyping(event.target), control: isControl(event.target) });
    if (action || paneHandlesKey(event)) event.stopPropagation();
    if (!action) return;
    switch (action.type) {
      case 'delete': editor.deleteSelected(); break;
      case 'undo': editor.undo(); break;
      case 'redo': editor.redo(); break;
      case 'apply': options.requestApply(); break;
      case 'edit': editor.editSelected(); break;
      case 'nudge': editor.nudge(action.dx, action.dy); break;
      case 'escape':
        if (!options.closePopovers()) {
          if (editor.session.selectedId) {
            editor.session.select(null);
            editor.refresh();
          } else {
            options.requestClose();
          }
        }
        break;
      case 'swallow': break;
    }
    event.preventDefault();
  };

  const stopOnly = (event: Event): void => {
    if (event instanceof KeyboardEvent && !paneHandlesKey(event)) return;
    event.stopPropagation();
  };

  const onPaste = (event: ClipboardEvent): void => {
    event.stopPropagation();
    if (isTyping(event.target)) return;
    const files = imageFilesOf(event.clipboardData?.files);
    if (files.length === 0) return;
    event.preventDefault();
    void editor.addPictures(files);
  };

  const onPointerDown = (event: PointerEvent): void => {
    if (isTyping(event.target)) return;
    if (document.activeElement !== pane) pane.focus({ preventScroll: true });
  };

  pane.addEventListener('keydown', onKeyDown);
  pane.addEventListener('keyup', stopOnly);
  pane.addEventListener('keypress', stopOnly);
  pane.addEventListener('copy', stopOnly);
  pane.addEventListener('cut', stopOnly);
  pane.addEventListener('paste', onPaste);
  pane.addEventListener('pointerdown', onPointerDown, true);
  return () => {
    pane.removeEventListener('keydown', onKeyDown);
    pane.removeEventListener('keyup', stopOnly);
    pane.removeEventListener('keypress', stopOnly);
    pane.removeEventListener('copy', stopOnly);
    pane.removeEventListener('cut', stopOnly);
    pane.removeEventListener('paste', onPaste);
    pane.removeEventListener('pointerdown', onPointerDown, true);
  };
}
