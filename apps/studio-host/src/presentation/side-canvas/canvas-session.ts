/**
 * One open diagram: the scratch deck, ITS OWN undo history (never the document's), the selection and the dirty
 * baseline (PURE, no DOM). The pane and the keyboard handler call these methods; every method that changes the deck
 * takes the undo snapshot itself, so a caller cannot forget it.
 */
import { cloneDeck, DeckHistory, reorderElementZ, type PresentationDeck, type SlideElement } from '../model/slide-model';
import {
  canAddElement,
  canvasBackgroundOf,
  canvasSizeOf,
  canvasSlide,
  clampDeckElements,
  createScratchDeck,
  isCanvasEmpty,
  resizeScratchDeck,
  setCanvasBackground,
  type CanvasBackground,
} from './canvas-deck';
import { findElement, nudgeElement, placeOnCanvas, removeElement } from './canvas-elements';
import { presetById, ratioIdForSize, type CanvasRatioId, type CanvasSize } from './canvas-presets';
import { deckToGraphicSpec } from './canvas-spec';
import type { GraphicSpec } from '../../host/graphic-spec/graphic-spec-codec';

export type ZOrderAction = 'front' | 'back' | 'forward' | 'backward';

export class CanvasSession {
  deck: PresentationDeck;
  selectedId: string | null = null;
  private readonly history = new DeckHistory(60);
  private baseline: string;

  constructor(deck: PresentationDeck) {
    this.deck = deck;
    this.baseline = this.specJson();
  }

  static blank(ratio: CanvasRatioId, background: CanvasBackground = 'white'): CanvasSession {
    return new CanvasSession(createScratchDeck(ratio, { background }));
  }

  get elements(): SlideElement[] {
    return canvasSlide(this.deck).elements;
  }

  get size(): CanvasSize {
    return canvasSizeOf(this.deck);
  }

  get background(): CanvasBackground {
    return canvasBackgroundOf(this.deck);
  }

  /** Preset the canvas belongs to ('custom' for a spec from elsewhere). */
  get ratioId(): CanvasRatioId | 'custom' {
    return ratioIdForSize(this.size);
  }

  get selected(): SlideElement | null {
    return findElement(this.deck, this.selectedId);
  }

  isEmpty(): boolean {
    return isCanvasEmpty(this.deck);
  }

  canAdd(): boolean {
    return canAddElement(this.deck);
  }

  toSpec(): GraphicSpec {
    return deckToGraphicSpec(this.deck);
  }

  private specJson(): string {
    return JSON.stringify(this.toSpec());
  }

  /** Differs from what was loaded or last applied. */
  isDirty(): boolean {
    return this.specJson() !== this.baseline;
  }

  markClean(): void {
    this.baseline = this.specJson();
  }

  select(id: string | null): void {
    this.selectedId = id && findElement(this.deck, id) ? id : null;
  }

  /** Canvas callbacks (drag, resize, inline text): snapshot BEFORE the change begins. */
  beforeMutate(): void {
    this.history.push(this.deck);
  }

  /** After a drag or resize: bring strays back and drop a selection that no longer exists. */
  afterMutate(): void {
    clampDeckElements(this.deck);
    if (this.selectedId && !findElement(this.deck, this.selectedId)) this.selectedId = null;
  }

  /** Runs `change` and records ONE undo step, but only when it reports a change. */
  edit(change: () => boolean): boolean {
    const before = cloneDeck(this.deck);
    const changed = change();
    if (changed) this.history.push(before);
    return changed;
  }

  add(el: SlideElement, options: { place?: boolean } = {}): boolean {
    if (!this.canAdd()) return false;
    return this.edit(() => {
      placeOnCanvas(this.deck, el, options);
      this.selectedId = el.id;
      return true;
    });
  }

  deleteSelected(): boolean {
    const id = this.selectedId;
    if (!id) return false;
    return this.edit(() => {
      const removed = removeElement(this.deck, id);
      if (removed) this.selectedId = null;
      return removed;
    });
  }

  reorder(action: ZOrderAction): boolean {
    const id = this.selectedId;
    if (!id) return false;
    return this.edit(() => {
      const before = canvasSlide(this.deck).elements.map((el) => `${el.id}:${el.zIndex}`).join('|');
      reorderElementZ(canvasSlide(this.deck), id, action);
      return before !== canvasSlide(this.deck).elements.map((el) => `${el.id}:${el.zIndex}`).join('|');
    });
  }

  nudge(dx: number, dy: number): boolean {
    const id = this.selectedId;
    return id ? this.edit(() => nudgeElement(this.deck, id, dx, dy)) : false;
  }

  /** Ratio switch: content is scaled/shifted to stay inside. A no-op for the current ratio. */
  setRatio(id: CanvasRatioId): boolean {
    if (this.ratioId === id) return false;
    const target = presetById(id);
    return this.edit(() => {
      resizeScratchDeck(this.deck, { w: target.w, h: target.h });
      return true;
    });
  }

  setBackground(background: CanvasBackground): boolean {
    if (this.background === background) return false;
    return this.edit(() => {
      setCanvasBackground(this.deck, background);
      return true;
    });
  }

  canUndo(): boolean {
    return this.history.canUndo();
  }

  canRedo(): boolean {
    return this.history.canRedo();
  }

  undo(): boolean {
    const restored = this.history.undo(this.deck);
    return restored ? this.swap(restored) : false;
  }

  redo(): boolean {
    const restored = this.history.redo(this.deck);
    return restored ? this.swap(restored) : false;
  }

  private swap(deck: PresentationDeck): boolean {
    this.deck = deck;
    if (this.selectedId && !findElement(deck, this.selectedId)) this.selectedId = null;
    return true;
  }
}
