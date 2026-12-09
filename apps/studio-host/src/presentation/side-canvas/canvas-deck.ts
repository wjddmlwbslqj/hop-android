/**
 * The scratch deck behind the document side canvas (PURE): ONE slide with a custom width/height. It reuses the slide
 * model, canvas and rasterizer unchanged; nothing here is ever written to a presentation file.
 */
import { createId, type PresentationDeck, type Slide, type SlideElement } from '../model/slide-model';
import { fitElementsIntoCanvas, keepAllReachable } from './canvas-geometry';
import { clampCanvasSize, presetById, type CanvasRatioId, type CanvasSize } from './canvas-presets';

export type CanvasBackground = 'white' | 'transparent';

export const CANVAS_WHITE = '#FFFFFF';
export const CANVAS_TRANSPARENT = 'transparent';
/** The pane stays responsive and the carrier small: a diagram this big is already unreadable on a page. */
export const MAX_CANVAS_ELEMENTS = 200;

function aspectLabel(size: CanvasSize): PresentationDeck['aspectRatio'] {
  return Math.abs(size.w / size.h - 4 / 3) < Math.abs(size.w / size.h - 16 / 9) ? '4:3' : '16:9';
}

function emptySlide(background: CanvasBackground): Slide {
  return {
    id: createId('sld'),
    title: '',
    layout: 'blank',
    bg: background === 'transparent' ? CANVAS_TRANSPARENT : CANVAS_WHITE,
    transition: 'none',
    transitionMs: 0,
    notes: '',
    elements: [],
  };
}

export function createScratchDeck(
  size: CanvasSize | CanvasRatioId,
  options: { background?: CanvasBackground; elements?: SlideElement[] } = {},
): PresentationDeck {
  const clean = typeof size === 'string' ? presetById(size) : clampCanvasSize(size);
  const slide = emptySlide(options.background ?? 'white');
  if (options.elements) slide.elements = options.elements;
  return {
    title: 'diagram',
    aspectRatio: aspectLabel(clean),
    slideWidthPt: clean.w,
    slideHeightPt: clean.h,
    themeId: 'clean',
    slides: [slide],
    activeSlideIndex: 0,
  };
}

/** The one slide of a scratch deck (always present: the factory creates it and undo only restores clones of it). */
export function canvasSlide(deck: PresentationDeck): Slide {
  if (deck.slides.length === 0) deck.slides.push(emptySlide('white'));
  return deck.slides[0];
}

export function canvasSizeOf(deck: PresentationDeck): CanvasSize {
  return { w: deck.slideWidthPt, h: deck.slideHeightPt };
}

export function canvasBackgroundOf(deck: PresentationDeck): CanvasBackground {
  return canvasSlide(deck).bg === CANVAS_TRANSPARENT ? 'transparent' : 'white';
}

export function setCanvasBackground(deck: PresentationDeck, background: CanvasBackground): void {
  const slide = canvasSlide(deck);
  slide.bg = background === 'transparent' ? CANVAS_TRANSPARENT : CANVAS_WHITE;
  delete slide.bgGradient;
}

/** Ratio switch: new size, content scaled/shifted so nothing is cut off. Returns true when elements changed. */
export function resizeScratchDeck(deck: PresentationDeck, size: CanvasSize): boolean {
  const next = clampCanvasSize(size);
  deck.slideWidthPt = next.w;
  deck.slideHeightPt = next.h;
  deck.aspectRatio = aspectLabel(next);
  return fitElementsIntoCanvas(canvasSlide(deck).elements, next);
}

/** After a drag/resize: no element may end up completely outside the canvas. */
export function clampDeckElements(deck: PresentationDeck): number {
  return keepAllReachable(canvasSlide(deck).elements, canvasSizeOf(deck));
}

export function elementCount(deck: PresentationDeck): number {
  return canvasSlide(deck).elements.length;
}

export function canAddElement(deck: PresentationDeck): boolean {
  return elementCount(deck) < MAX_CANVAS_ELEMENTS;
}

/** An empty canvas (no elements) has nothing worth inserting or confirming to discard. */
export function isCanvasEmpty(deck: PresentationDeck): boolean {
  return elementCount(deck) === 0;
}
