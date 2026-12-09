/**
 * Speaker-notes bar. Typing is undoable, coalesced into one history step per focus session / 800 ms idle gap
 * (see `createEditCoalescer`), and the textarea is never touched while an IME composition is running.
 */
import { t } from '../../hop-i18n';
import { createEditCoalescer, type EditCoalescer } from '../model/edit-coalescer';
import type { SlideHostState } from './slide-host-state';

export interface NotesBar {
  element: HTMLElement;
  /** reflect the active slide's notes in the textarea (no-op while composing or when already equal) */
  sync(): void;
  destroy(): void;
}

export function createNotesBar(
  state: SlideHostState,
  opts: { coalescer?: EditCoalescer; now?: () => number } = {},
): NotesBar {
  const coalescer = opts.coalescer ?? createEditCoalescer();
  const now = opts.now ?? (() => performance.now());
  let composing = false;
  let ownEdit = false;

  const wrap = document.createElement('div');
  wrap.className = 'hop-sl-notes-bar';
  const label = document.createElement('span');
  label.className = 'hop-sl-notes-lbl';
  label.textContent = `📝 ${t('hop.deck.speakerNotes')}`;
  const input = document.createElement('textarea');
  input.id = 'hop-sl-notes-input';
  input.className = 'hop-sl-notes-input';
  input.rows = 2;
  input.placeholder = t('hop.deck.speakerNotesPlaceholder');
  input.setAttribute('aria-label', t('hop.deck.speakerNotes'));
  wrap.append(label, input);

  input.addEventListener('compositionstart', () => {
    composing = true;
    coalescer.hold(true);
  });
  input.addEventListener('compositionend', () => {
    composing = false;
    coalescer.hold(false, now());
  });
  input.addEventListener('input', () => {
    const slide = state.getSlide();
    if (coalescer.shouldPush(now(), slide.id)) state.beforeMutate();
    slide.notes = input.value;
    ownEdit = true;
    try {
      state.notifyEdit();
    } finally {
      ownEdit = false;
    }
  });
  input.addEventListener('blur', () => {
    composing = false;
    coalescer.end();
  });

  // Anything that did not come from this textarea (undo/redo/open, slide switch, selection, another mutation, save)
  // closes the current typing step: later typing must not be folded into a step that predates that change.
  const unsubscribe = state.onChange(() => {
    if (!ownEdit && !composing) coalescer.end();
  });

  return {
    element: wrap,
    sync() {
      if (composing) return;
      const notes = state.getSlide().notes;
      if (input.value !== notes) input.value = notes;
    },
    destroy() {
      unsubscribe();
      wrap.remove();
    },
  };
}
