/**
 * Small pure helpers the slide host uses to mutate a deck. No DOM, no history: the caller decides when to snapshot.
 */
import { createId, type PresentationDeck, type Slide, type SlideElement } from './slide-model';

/** Fields of any element kind except its identity. */
type PatchOf<T> = T extends unknown ? Partial<Omit<T, 'id' | 'kind'>> : never;
export type SlideElementPatch = PatchOf<SlideElement>;

export interface SlideSelection {
  slideId: string;
  slideIndex: number;
  elementIds: string[];
}

export function findSlideById(deck: PresentationDeck, slideId: string): { slide: Slide; index: number } | null {
  const index = deck.slides.findIndex((s) => s.id === slideId);
  return index < 0 ? null : { slide: deck.slides[index], index };
}

export function findElementById(slide: Slide, elementId: string): SlideElement | null {
  return slide.elements.find((el) => el.id === elementId) ?? null;
}

/** `deleteSlide` is a no-op for the last remaining slide; callers skip the history step in that case. */
export function canDeleteSlide(deck: PresentationDeck, index: number): boolean {
  return deck.slides.length > 1 && index >= 0 && index < deck.slides.length;
}

/** `moveSlide` is a no-op for identical or out-of-range indices; callers skip the history step in that case. */
export function canMoveSlide(deck: PresentationDeck, from: number, to: number): boolean {
  const last = deck.slides.length - 1;
  return from !== to && from >= 0 && to >= 0 && from <= last && to <= last;
}

/** z-index that puts a new element on top of everything on the slide. */
export function nextElementZIndex(slide: Slide): number {
  return slide.elements.length ? Math.max(...slide.elements.map((item) => item.zIndex)) + 1 : 1;
}

function cloneValue<T>(value: T): T {
  return typeof value === 'object' && value !== null ? (JSON.parse(JSON.stringify(value)) as T) : value;
}

/**
 * Merge `patch` into `el` in place. `id` and `kind` can never change; an `undefined` value removes the property.
 * Object/array values are copied so the caller's patch is never aliased into the deck.
 */
export function applyElementPatch(el: SlideElement, patch: SlideElementPatch): void {
  const target = el as unknown as Record<string, unknown>;
  for (const [key, value] of Object.entries(patch as Record<string, unknown>)) {
    if (key === 'id' || key === 'kind') continue;
    if (value === undefined) delete target[key];
    else target[key] = cloneValue(value);
  }
}

export function describeSelection(deck: PresentationDeck, selectedId: string | null): SlideSelection {
  const slideIndex = Math.min(Math.max(deck.activeSlideIndex, 0), Math.max(deck.slides.length - 1, 0));
  const slide = deck.slides[slideIndex];
  const present = Boolean(slide && selectedId && slide.elements.some((el) => el.id === selectedId));
  return { slideId: slide?.id ?? '', slideIndex, elementIds: present && selectedId ? [selectedId] : [] };
}

/** Copy of `el` for paste: unique id (also for two pastes in the same millisecond), offset so it does not hide the original. */
export function cloneElementForPaste(el: SlideElement, offset = 24): SlideElement {
  const copy = JSON.parse(JSON.stringify(el)) as SlideElement;
  copy.id = createId(copy.kind);
  copy.x += offset;
  copy.y += offset;
  return copy;
}
