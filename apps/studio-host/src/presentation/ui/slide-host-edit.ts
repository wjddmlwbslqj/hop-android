/**
 * Slide / element mutations of the slide host. Every mutation goes through `state.beforeMutate()` (one undo step,
 * dirty flag) and ends with `deps.sync()` (re-render + change notification).
 */
import { t } from '../../hop-i18n';
import {
  applyElementPatch,
  canDeleteSlide,
  canMoveSlide,
  cloneElementForPaste,
  findElementById,
  findSlideById,
  nextElementZIndex,
  type SlideElementPatch,
} from '../model/slide-edit-ops';
import {
  alignElementToSlide,
  createImageElement,
  createShapeElement,
  createSlideFromLayout,
  createTextElement,
  deleteSlide,
  duplicateElement,
  duplicateSlide,
  moveSlide,
  reorderElementZ,
  type PresentationDeck,
  type ShapePreset,
  type SlideElement,
  type SlideLayoutKind,
} from '../model/slide-model';
import { getSlideTheme } from '../model/themes';
import type { SlideHostState } from './slide-host-state';

export interface SlideEditDeps {
  state: SlideHostState;
  lang: () => 'ko' | 'en';
  /** re-render everything and notify `onChange` listeners */
  sync: () => void;
}

export interface SlideEdit {
  insertSlide(layout: SlideLayoutKind): void;
  duplicateActiveSlide(): void;
  deleteActiveSlide(): void;
  moveSlideTo(from: number, to: number): void;
  addElementAndSelect(el: SlideElement): void;
  addElementTo(slideId: string, el: SlideElement): boolean;
  replaceElement(slideId: string, elementId: string, patch: SlideElementPatch): boolean;
  deleteElement(id: string): void;
  deleteSelected(): boolean;
  duplicateElementById(id: string): void;
  arrangeZ(id: string, dir: 'front' | 'back'): void;
  alignToSlide(id: string, align: 'center' | 'middle'): void;
  copySelected(): boolean;
  pasteClipboard(): boolean;
  insertTextBox(): void;
  insertShape(preset: ShapePreset): void;
  insertImageFile(file: File): void;
  /** one undo step: adopt a deck produced by a pure transform (outline edits, find/replace) */
  applyDeckThroughHistory(next: PresentationDeck): void;
}

export function createSlideEdit(deps: SlideEditDeps): SlideEdit {
  const { state, lang, sync } = deps;
  const theme = () => getSlideTheme(state.getDeck().themeId);
  let clipboardEl: SlideElement | null = null;

  // `beforeMutate` snapshots a clone: the live deck/slide/element objects stay valid for the in-place edit that follows.
  const addToSlide = (slideId: string, el: SlideElement): boolean => {
    const found = findSlideById(state.getDeck(), slideId);
    if (!found) return false;
    state.beforeMutate();
    el.zIndex = nextElementZIndex(found.slide);
    found.slide.elements.push(el);
    if (state.getSlide().id === slideId) state.setSelectedId(el.id);
    sync();
    return true;
  };

  const edit: SlideEdit = {
    insertSlide(layout) {
      state.beforeMutate();
      const deck = state.getDeck();
      deck.slides.splice(deck.activeSlideIndex + 1, 0, createSlideFromLayout(layout, theme(), lang(), deck.slideWidthPt, deck.slideHeightPt));
      state.setActiveSlide(deck.activeSlideIndex + 1);
      sync();
    },
    duplicateActiveSlide() {
      state.beforeMutate();
      duplicateSlide(state.getDeck(), state.getDeck().activeSlideIndex);
      state.setSelectedId(null);
      sync();
    },
    deleteActiveSlide() {
      const deck = state.getDeck();
      if (!canDeleteSlide(deck, deck.activeSlideIndex)) return;
      state.beforeMutate();
      deleteSlide(deck, deck.activeSlideIndex);
      state.setSelectedId(null);
      sync();
    },
    moveSlideTo(from, to) {
      if (!canMoveSlide(state.getDeck(), from, to)) return;
      state.beforeMutate();
      moveSlide(state.getDeck(), from, to);
      sync();
    },
    addElementAndSelect(el) {
      addToSlide(state.getSlide().id, el);
    },
    addElementTo: addToSlide,
    replaceElement(slideId, elementId, patch) {
      const slide = findSlideById(state.getDeck(), slideId)?.slide;
      const el = slide ? findElementById(slide, elementId) : null;
      if (!el) return false;
      state.beforeMutate();
      applyElementPatch(el, patch);
      sync();
      return true;
    },
    deleteElement(id) {
      state.beforeMutate();
      const slide = state.getSlide();
      slide.elements = slide.elements.filter((e) => e.id !== id);
      if (state.getSelectedId() === id) state.setSelectedId(null);
      sync();
    },
    deleteSelected() {
      const id = state.getSelectedId();
      if (!id) return false;
      edit.deleteElement(id);
      return true;
    },
    duplicateElementById(id) {
      state.beforeMutate();
      const copy = duplicateElement(state.getSlide(), id);
      if (copy) state.setSelectedId(copy.id);
      sync();
    },
    arrangeZ(id, dir) {
      state.beforeMutate();
      reorderElementZ(state.getSlide(), id, dir);
      sync();
    },
    alignToSlide(id, align) {
      state.beforeMutate();
      alignElementToSlide(state.getDeck(), state.getSlide(), id, align);
      sync();
    },
    copySelected() {
      const el = state.getSelectedElement();
      if (!el) return false;
      clipboardEl = JSON.parse(JSON.stringify(el)) as SlideElement;
      return true;
    },
    pasteClipboard() {
      if (!clipboardEl) return false;
      edit.addElementAndSelect(cloneElementForPaste(clipboardEl));
      return true;
    },
    insertTextBox() {
      edit.addElementAndSelect(createTextElement({ text: t('hop.brandingLeaks.newTextBox'), color: theme().titleColor }));
    },
    insertShape(preset) {
      edit.addElementAndSelect(createShapeElement(preset, theme()));
    },
    insertImageFile(file) {
      const reader = new FileReader();
      reader.onload = () => {
        if (typeof reader.result !== 'string') return;
        edit.addElementAndSelect(createImageElement(reader.result, file.type || 'image/png', { alt: file.name }));
      };
      reader.readAsDataURL(file);
    },
    applyDeckThroughHistory(next) {
      state.beforeMutate();
      state.adoptDeck(next);
      sync();
    },
  };
  return edit;
}
