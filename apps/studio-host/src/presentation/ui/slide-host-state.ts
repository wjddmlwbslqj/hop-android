/**
 * Deck, history, dirty flag and selection of the slide host. DOM-free so it is unit-testable in node.
 *
 * `deck` is REPLACED on undo/redo/open: never cache the deck, a slide or an element - call `getDeck()` and use ids.
 */
import { createDirtyTracker, type DirtyTracker } from '../model/dirty-tracker';
import { describeSelection, findElementById, type SlideSelection } from '../model/slide-edit-ops';
import { DeckHistory, type PresentationDeck, type Slide, type SlideElement } from '../model/slide-model';

export type { SlideSelection };

export type SlideHostChangeReason =
  /** a mutation was applied (also: speaker notes typing) */
  | 'edit'
  | 'selection'
  /** active slide changed */
  | 'slide'
  /** the deck object was replaced (undo, redo, open) */
  | 'deck'
  /** dirty flag changed without content change (saved) */
  | 'dirty';

export interface SlideHostChange {
  reason: SlideHostChangeReason;
  dirty: boolean;
}

export type SlideHostChangeListener = (change: SlideHostChange) => void;

export const SLIDE_HISTORY_LIMIT = 60;

export interface SlideHostState {
  getDeck(): PresentationDeck;
  /** active slide (never undefined: a deck always keeps at least one slide) */
  getSlide(): Slide;
  getSelectedId(): string | null;
  getSelectedElement(): SlideElement | null;
  getSelection(): SlideSelection;
  setSelectedId(id: string | null): void;
  setActiveSlide(index: number, opts?: { keepSelection?: boolean }): boolean;
  /** call BEFORE mutating the deck in place; pushes one undo step and marks the deck dirty */
  beforeMutate(): void;
  /**
   * The next `beforeMutate()` of the SAME task joins the last undo step instead of pushing a new one (a chart placed
   * on the blank slide made for it is one action). Unused joins expire at the end of the task.
   */
  joinNextMutation(): void;
  /** call AFTER the mutation was applied and rendered; notifies `onChange` listeners once per mutation */
  settle(): void;
  /**
   * Swap in a NEW deck object produced by a pure transform (outline edits, find/replace) as ONE history step:
   * call `beforeMutate()` first, then this, then the host `sync()` (which settles). History and dirty tracking are kept
   * (unlike `replaceDeck`); the selection survives when its element is still on the active slide.
   */
  adoptDeck(next: PresentationDeck): void;
  /** content changed inside an already open undo step (coalesced typing): notify without pushing history */
  notifyEdit(): void;
  undo(): boolean;
  redo(): boolean;
  canUndo(): boolean;
  canRedo(): boolean;
  /** swap in another deck: history cleared, selection cleared, clean unless `dirty` */
  replaceDeck(deck: PresentationDeck, opts?: { dirty?: boolean }): void;
  isDirty(): boolean;
  markClean(): void;
  onChange(listener: SlideHostChangeListener): () => void;
}

export function createSlideHostState(initial: PresentationDeck, maxHistory = SLIDE_HISTORY_LIMIT): SlideHostState {
  let deck = initial;
  let selectedId: string | null = null;
  let editPending = false;
  let joinNext = false;
  const history = new DeckHistory(maxHistory);
  const dirty: DirtyTracker = createDirtyTracker(maxHistory);
  const listeners = new Set<SlideHostChangeListener>();

  const emit = (reason: SlideHostChangeReason) => {
    const change: SlideHostChange = { reason, dirty: dirty.isDirty() };
    for (const listener of [...listeners]) listener(change);
  };

  const slide = (): Slide => deck.slides[deck.activeSlideIndex] ?? deck.slides[0];

  const swapDeck = (next: PresentationDeck) => {
    deck = next;
    selectedId = null;
    emit('deck');
  };

  return {
    getDeck: () => deck,
    getSlide: slide,
    getSelectedId: () => selectedId,
    getSelectedElement: () => (selectedId ? findElementById(slide(), selectedId) : null),
    getSelection: () => describeSelection(deck, selectedId),
    setSelectedId(id) {
      if (id === selectedId) return;
      selectedId = id;
      emit('selection');
    },
    setActiveSlide(index, opts) {
      if (deck.slides.length === 0 || !Number.isFinite(index)) return false;
      const next = Math.min(Math.max(Math.trunc(index), 0), deck.slides.length - 1);
      const moved = next !== deck.activeSlideIndex;
      const clearsSelection = !opts?.keepSelection && selectedId !== null;
      deck.activeSlideIndex = next;
      if (clearsSelection) selectedId = null;
      if (moved || clearsSelection) emit('slide');
      return moved;
    },
    joinNextMutation() {
      joinNext = true;
      queueMicrotask(() => { joinNext = false; });
    },
    beforeMutate() {
      if (joinNext) {
        // Same history entry: the dirty tracker counts history entries, so it must not count this one twice.
        joinNext = false;
      } else {
        history.push(deck);
        dirty.recordMutation();
      }
      editPending = true;
    },
    settle() {
      if (!editPending) return;
      editPending = false;
      emit('edit');
    },
    notifyEdit() {
      editPending = false;
      emit('edit');
    },
    adoptDeck(next) {
      deck = next;
      if (selectedId && !slide().elements.some((el) => el.id === selectedId)) selectedId = null;
    },
    undo() {
      const prev = history.undo(deck);
      if (!prev) return false;
      dirty.undo();
      swapDeck(prev);
      return true;
    },
    redo() {
      const next = history.redo(deck);
      if (!next) return false;
      dirty.redo();
      swapDeck(next);
      return true;
    },
    canUndo: () => history.canUndo(),
    canRedo: () => history.canRedo(),
    replaceDeck(next, opts) {
      history.clear();
      dirty.reset();
      if (opts?.dirty) dirty.markDirty();
      editPending = false;
      swapDeck(next);
    },
    isDirty: () => dirty.isDirty(),
    markClean() {
      const was = dirty.isDirty();
      dirty.markClean();
      if (was) emit('dirty');
    },
    onChange(listener) {
      listeners.add(listener);
      return () => { listeners.delete(listener); };
    },
  };
}
