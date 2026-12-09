/**
 * Slide tools of the host: the outline / script side panel and the find / replace bar, wired to the host state.
 * Everything here is composition: the behaviour lives in `slide-outline-*.ts`, `slide-find-*.ts` and the pure model.
 *
 *  - panel: a flex sibling left of the canvas column (never over the c1 side sheet `.hop-ts-pane`);
 *  - find bar: first child of the centre column;
 *  - Ctrl+F / Ctrl+H / F3 on `window` (the document-level shortcut policy ignores the slide workspace for find);
 *  - both reach the deck only through `edit.applyDeckThroughHistory` = ONE undo step per outline batch / replace.
 */
import { showToast } from '@/upstream/ui';
import { findSlideById } from '../model/slide-edit-ops';
import type { PresentationDeck } from '../model/slide-model';
import type { SlideEdit } from './slide-host-edit';
import type { NotesBar } from './slide-host-notes';
import type { SlideViewState } from './slide-host-panels';
import type { SlideHostState } from './slide-host-state';
import type { PresentationHostController } from './slide-host-types';
import { isComposingKeyEvent } from './slide-key-guard';
import { createSlideFindBar, type SlideFindBar } from './slide-find-bar';
import { createFindHighlighter, type FindHighlighter } from './slide-find-highlight';
import { createOutlinePanel, type OutlinePanel } from './slide-outline-panel';
import type { SlideRibbonCallbacks } from './slide-ribbon';

export interface SlideToolsDeps {
  state: SlideHostState;
  edit: Pick<SlideEdit, 'applyDeckThroughHistory'>;
  lang: () => 'ko' | 'en';
  view: Pick<SlideViewState, 'sorterOpen'>;
  /** full re-render + change notification (`syncAll`) */
  sync: () => void;
  undo: () => void;
  redo: () => void;
  notes: Pick<NotesBar, 'sync' | 'element'>;
  /** the canvas viewport (holds the main stage) */
  canvasElement: HTMLElement;
  /** workspace visible and no presenter open */
  isActive: () => boolean;
}

export interface SlideTools {
  mount(parts: { root: HTMLElement; mainRow: HTMLElement; centerCol: HTMLElement }): void;
  controller: Pick<PresentationHostController, 'toggleOutline' | 'isOutlineOpen' | 'openFind' | 'closeFind' | 'isFindOpen'>;
  ribbon: Pick<SlideRibbonCallbacks, 'onToggleOutline' | 'onFind' | 'onReplace'>;
  destroy(): void;
}

/** Dialogs and the c1 side sheet own their keys (Ctrl+F inside them is theirs). */
const KEY_OWNERS = '.hop-ts-pane, .hop-sl-modal-backdrop, [role="dialog"], [aria-modal="true"], #hop-slide-presenter';

export function createSlideTools(deps: SlideToolsDeps): SlideTools {
  const { state } = deps;
  let panel: OutlinePanel | null = null;
  let find: SlideFindBar | null = null;
  let highlighter: FindHighlighter | null = null;
  let mountRoot: HTMLElement | null = null;
  let mainRowEl: HTMLElement | null = null;
  let unsubscribe: (() => void) | null = null;
  let detachKeys: (() => void) | null = null;
  let resizeObserver: ResizeObserver | null = null;
  let refit = 0;

  const toast = (message: string, action?: { label: string; onClick: () => void }) => showToast({ message, ...(action ? { action } : {}) });
  const applyDeck = (next: PresentationDeck) => deps.edit.applyDeckThroughHistory(next);
  const focusCanvas = () => deps.canvasElement.focus({ preventScroll: true });

  const goToSlide = (slideId: string): boolean => {
    const found = findSlideById(state.getDeck(), slideId);
    if (!found) return false;
    deps.view.sorterOpen = false;
    const moved = state.setActiveSlide(found.index);
    if (moved) deps.sync();
    return true;
  };

  /** Jump target of the find bar: slide + (optional) selected element in one render. */
  const reveal = (slideId: string, elementId: string | null) => {
    const found = findSlideById(state.getDeck(), slideId);
    if (!found) return;
    deps.view.sorterOpen = false;
    state.setActiveSlide(found.index);
    state.setSelectedId(elementId);
    deps.sync();
  };

  const syncRibbon = () => {
    mountRoot?.querySelector('[data-sl-action="toggle-outline"]')?.classList.toggle('is-active', panel?.isOpen() ?? false);
  };

  const toggleOutline = (open?: boolean) => {
    if (!panel) return;
    panel.setOpen(open ?? !panel.isOpen());
  };
  const openFind = (opts?: { replace?: boolean }) => find?.open(opts);

  const onKeyDown = (e: KeyboardEvent) => {
    if (!deps.isActive() || isComposingKeyEvent(e)) return;
    const target = e.target as Element | null;
    if (target?.closest?.(KEY_OWNERS)) return;
    const mod = e.ctrlKey || e.metaKey;
    // `code` as well: on a Korean layout `key` is a jamo, not "f"
    const isKey = (letter: string) => e.key.toLowerCase() === letter || e.code === `Key${letter.toUpperCase()}`;
    if (mod && !e.altKey && !e.shiftKey && isKey('f')) {
      e.preventDefault();
      openFind({ replace: false });
    } else if (mod && !e.altKey && !e.shiftKey && isKey('h')) {
      e.preventDefault();
      openFind({ replace: true });
    } else if (e.key === 'F3' && find?.isOpen()) {
      e.preventDefault();
      find.step(e.shiftKey ? -1 : 1);
    }
  };

  return {
    mount({ root, mainRow, centerCol }) {
      mountRoot = root;
      mainRowEl = mainRow;
      deps.canvasElement.tabIndex = -1;
      panel = createOutlinePanel({
        state,
        getDeck: state.getDeck,
        lang: deps.lang,
        applyDeck,
        goToSlide,
        undo: deps.undo,
        redo: deps.redo,
        toast: (message) => toast(message),
        focusCanvas,
        syncNotes: deps.notes.sync,
        onToggled: (open) => {
          mainRow.classList.toggle('has-outline', open);
          syncRibbon();
        },
      });
      mainRow.insertBefore(panel.element, centerCol);
      highlighter = createFindHighlighter({ viewport: deps.canvasElement, notesBar: deps.notes.element, getDeck: state.getDeck });
      find = createSlideFindBar({
        getDeck: state.getDeck,
        getSelectionIds: () => state.getSelection().elementIds,
        applyDeck,
        reveal,
        undo: deps.undo,
        toast,
        focusCanvas,
        revealNotesMatch: (start, end) => {
          const input = deps.notes.element.querySelector('textarea');
          if (!input) return focusCanvas();
          input.focus();
          input.setSelectionRange(start, end);
        },
        highlighter,
      });
      centerCol.prepend(find.element);
      unsubscribe = state.onChange(({ reason }) => {
        panel?.onHostChange(reason);
        find?.onHostChange(reason);
      });
      window.addEventListener('keydown', onKeyDown);
      detachKeys = () => window.removeEventListener('keydown', onKeyDown);
      // opening / closing the panel or the find bar resizes the canvas column: fit the slide again (one frame later)
      if (typeof ResizeObserver !== 'undefined') {
        resizeObserver = new ResizeObserver(() => {
          if (refit || !deps.isActive()) return;
          refit = requestAnimationFrame(() => {
            refit = 0;
            if (deps.isActive()) deps.sync();
          });
        });
        resizeObserver.observe(deps.canvasElement);
      }
    },
    controller: {
      toggleOutline,
      isOutlineOpen: () => panel?.isOpen() ?? false,
      openFind,
      closeFind: () => find?.close(),
      isFindOpen: () => find?.isOpen() ?? false,
    },
    ribbon: {
      onToggleOutline: () => toggleOutline(),
      onFind: () => openFind({ replace: false }),
      onReplace: () => openFind({ replace: true }),
    },
    destroy() {
      detachKeys?.();
      unsubscribe?.();
      resizeObserver?.disconnect();
      if (refit) cancelAnimationFrame(refit);
      find?.destroy();
      highlighter?.destroy();
      panel?.destroy();
      mainRowEl?.classList.remove('has-outline');
    },
  };
}
