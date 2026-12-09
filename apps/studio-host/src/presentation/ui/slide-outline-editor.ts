/**
 * Behaviour of the Outline tab: keeps a WORKING row list (it may hold rows the deck cannot, e.g. a still empty bullet),
 * applies key / paste / toolbar edits to it and writes it into the deck through history in debounced batches.
 *
 *  - ONE undo step per batch: `deps.applyDeck` = beforeMutate + adoptDeck + sync (see `SlideEdit.applyDeckThroughHistory`);
 *  - never re-renders under an IME composition (the batch timer defers while one is running);
 *  - after a batch the rows are re-bound to the identities the deck now has, so the next batch updates instead of
 *    creating the same slides again;
 *  - the deck is re-read with `getDeck()` every time: undo / redo replace the deck object.
 */
import { t } from '../../hop-i18n';
import { createBatchTimer } from '../model/batch-timer';
import {
  breakRowAtNewlines,
  pasteIntoOutline,
  resolveOutlineKey,
  type CaretTarget,
  type OutlineKeyAction,
} from '../model/outline-keys';
import { commitOutlineRows, slideIdOfRow } from '../model/outline-session';
import { outlineToolEdit, sameOutlineContent, type OutlineToolKind } from '../model/outline-tools';
import {
  flattenDeckToOutline,
  outlineSetText,
  type OutlineEdit,
  type OutlineRow,
} from '../pure';
import type { PresentationDeck } from '../model/slide-model';
import { createOutlineRowsView, type OutlineRowsView } from './slide-outline-rows';

export const OUTLINE_QUIET_MS = 450;
export const OUTLINE_MAX_WAIT_MS = 2500;

export interface OutlineEditorDeps {
  getDeck(): PresentationDeck;
  lang(): 'ko' | 'en';
  /** replace the deck as ONE history step and re-render the host */
  applyDeck(next: PresentationDeck): void;
  goToSlide(slideId: string): boolean;
  undo(): void;
  redo(): void;
  toast(message: string): void;
  /** Esc: give the focus back to the slide canvas */
  focusCanvas(): void;
}

export interface OutlineToolAction {
  kind: OutlineToolKind;
}

export interface OutlineEditor {
  element: HTMLElement;
  /** (re)build the rows from the deck; call when the tab becomes visible */
  open(): void;
  /** flush the pending batch (blur, close, undo) */
  flush(): void;
  /** flush and stop following the deck (the panel was closed) */
  close(): void;
  /** the host changed: `own` is false for changes that did not come from this editor */
  onHostChange(reason: 'edit' | 'selection' | 'slide' | 'deck' | 'dirty'): void;
  runTool(action: OutlineToolAction): void;
  /** kind / index of the row the toolbar acts on (last focused) */
  currentRow(): OutlineRow | null;
  hasPending(): boolean;
  isRendering(): boolean;
  destroy(): void;
}

let keySeq = 0;
const makeRowKey = (): string => {
  keySeq += 1;
  return `new:ed-${keySeq.toString(36)}`;
};

export function createOutlineEditor(deps: OutlineEditorDeps, onToolbarState: () => void = () => {}): OutlineEditor {
  let rows: OutlineRow[] = [];
  let lastFocusKey: string | null = null;
  let ownApply = false;
  let externalPending = false;
  let opened = false;

  const activeSlideId = (): string | null => {
    const deck = deps.getDeck();
    return deck.slides[deck.activeSlideIndex]?.id ?? null;
  };
  const indexOfKey = (key: string | null) => (key === null ? -1 : rows.findIndex((r) => r.key === key));

  const view: OutlineRowsView = createOutlineRowsView({
    onInput: (index, value) => onInput(index, value),
    onKeyDown: (index, e) => onKeyDown(index, e),
    onPaste: (index, e) => onPaste(index, e),
    onActivate: (index) => onActivate(index),
    onCompositionEnd: () => timer.schedule(),
  });
  const timer = createBatchTimer(() => commit(), {
    delayMs: OUTLINE_QUIET_MS,
    maxWaitMs: OUTLINE_MAX_WAIT_MS,
    shouldDefer: () => view.isComposing(),
  });

  const render = () => view.render(rows, activeSlideId());

  const rebuildFromDeck = () => {
    const next = flattenDeckToOutline(deps.getDeck());
    if (sameOutlineContent(rows, next)) {
      view.setActiveSlide(rows, activeSlideId());
      return;
    }
    const hadFocus = view.focusedIndex();
    rows = next;
    render();
    // the focused row may be gone (undo of a row that was just typed): keep the caret in the list
    if (hadFocus >= 0 && view.focusedIndex() < 0 && rows.length > 0) {
      view.focusRow(Math.min(hadFocus, rows.length - 1), 'end');
    }
  };

  const rebind = (next: readonly OutlineRow[]) => {
    if (next.length === rows.length) {
      const pairs = rows.map((r, i): [string, string] => [r.key, next[i].key]);
      view.rekey(pairs);
      const focusIndex = indexOfKey(lastFocusKey);
      if (focusIndex >= 0) lastFocusKey = next[focusIndex].key;
    }
    rows = next as OutlineRow[];
  };

  function commit(): void {
    const deck = deps.getDeck();
    const result = commitOutlineRows(deck, rows, deps.lang());
    if (result.applied.rejected) {
      deps.toast(t('hop.slideOutline.rejected'));
      rows = flattenDeckToOutline(deck);
      render();
      return;
    }
    if (result.applied.deck !== deck) {
      ownApply = true;
      try {
        deps.applyDeck(result.applied.deck);
      } finally {
        ownApply = false;
      }
    }
    if (externalPending) {
      externalPending = false;
      rebuildFromDeck();
      return;
    }
    rebind(result.rows);
    render();
  }

  function setRows(edit: OutlineEdit, caret: CaretTarget): void {
    rows = edit.rows;
    render();
    if (edit.focus >= 0 && edit.focus < rows.length) {
      view.focusRow(edit.focus, caret);
      lastFocusKey = rows[edit.focus].key;
    }
    timer.schedule();
    onToolbarState();
  }

  function onInput(index: number, value: string): void {
    if (index < 0 || !rows[index]) return;
    const split = /[\r\n]/.test(value) ? breakRowAtNewlines(rows, index, value, makeRowKey) : null;
    if (split) {
      setRows(split.edit, split.caret);
      return;
    }
    rows = outlineSetText(rows, index, value).rows;
    timer.schedule();
  }

  function onPaste(index: number, e: ClipboardEvent): void {
    const text = e.clipboardData?.getData('text/plain') ?? '';
    const caret = view.readCaret(index);
    if (!caret || !text) return;
    const pasted = pasteIntoOutline(rows, index, caret, text, makeRowKey);
    if (!pasted) return;
    e.preventDefault();
    setRows(pasted.edit, pasted.caret);
  }

  function onActivate(index: number): void {
    const row = rows[index];
    if (!row) return;
    lastFocusKey = row.key;
    onToolbarState();
    const slideId = slideIdOfRow(rows, index);
    if (slideId && slideId !== activeSlideId()) deps.goToSlide(slideId);
  }

  function runKeyAction(action: OutlineKeyAction): void {
    switch (action.type) {
      case 'edit': setRows(action.edit, action.caret); break;
      case 'focus': view.focusRow(action.index, action.caret); break;
      case 'undo': flushThen(deps.undo); break;
      case 'redo': flushThen(deps.redo); break;
      case 'leave':
        flush();
        deps.focusCanvas();
        break;
      default: break;
    }
  }

  function onKeyDown(index: number, e: KeyboardEvent): void {
    const caret = view.readCaret(index);
    if (!caret) return;
    const action = resolveOutlineKey(rows, index, e, caret, makeRowKey);
    if (action.type === 'pass') return;
    e.preventDefault();
    e.stopPropagation();
    runKeyAction(action);
  }

  function flush(): void {
    timer.flush();
  }
  function flushThen(fn: () => void): void {
    flush();
    fn();
  }

  function runTool(action: OutlineToolAction): void {
    let index = indexOfKey(lastFocusKey);
    if (index < 0) index = rows.length > 0 ? 0 : -1;
    if (index < 0) return;
    const result = outlineToolEdit(rows, index, action.kind, makeRowKey);
    if (result.type === 'lastSlide') deps.toast(t('hop.slideOutline.lastSlide'));
    else if (result.type === 'edit') setRows(result.edit, action.kind === 'addRow' || action.kind === 'addSlide' ? 0 : 'end');
  }

  return {
    element: view.element,
    open() {
      opened = true;
      rows = flattenDeckToOutline(deps.getDeck());
      render();
      view.autosizeAll();
    },
    flush,
    close() {
      flush();
      opened = false;
    },
    onHostChange(reason) {
      if (!opened || ownApply) return;
      if (reason === 'slide') {
        view.setActiveSlide(rows, activeSlideId());
        return;
      }
      if (reason !== 'edit' && reason !== 'deck') return;
      if (timer.isScheduled() || view.isComposing()) {
        externalPending = true;
        return;
      }
      rebuildFromDeck();
    },
    runTool,
    currentRow() {
      const i = indexOfKey(lastFocusKey);
      return i >= 0 ? rows[i] : null;
    },
    hasPending: () => timer.isScheduled(),
    isRendering: () => view.isRendering(),
    destroy() {
      timer.cancel();
      view.destroy();
    },
  };
}
