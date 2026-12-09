import { describe, expect, it } from 'vitest';
import { createSampleDeck } from './sample-decks';
import {
  applyElementPatch,
  canDeleteSlide,
  canMoveSlide,
  cloneElementForPaste,
  describeSelection,
  findElementById,
  findSlideById,
  nextElementZIndex,
} from './slide-edit-ops';
import { createTextElement, type ShapeElement, type SlideElement } from './slide-model';

describe('slide-edit-ops', () => {
  it('finds slides and elements by id', () => {
    const deck = createSampleDeck('pitch', 'en');
    const second = deck.slides[1];
    expect(findSlideById(deck, second.id)).toEqual({ slide: second, index: 1 });
    expect(findSlideById(deck, 'missing')).toBeNull();
    const el = second.elements[0];
    expect(findElementById(second, el.id)).toBe(el);
    expect(findElementById(second, 'missing')).toBeNull();
  });

  it('canDeleteSlide / canMoveSlide mirror the no-op rules of deleteSlide / moveSlide', () => {
    const deck = createSampleDeck('pitch', 'en');
    const last = deck.slides.length - 1;
    expect(canDeleteSlide(deck, 0)).toBe(true);
    expect(canDeleteSlide(deck, last + 1)).toBe(false);
    expect(canDeleteSlide(deck, -1)).toBe(false);
    expect(canMoveSlide(deck, 0, 1)).toBe(true);
    expect(canMoveSlide(deck, 1, 1)).toBe(false);
    expect(canMoveSlide(deck, 0, -1)).toBe(false);
    expect(canMoveSlide(deck, last, last + 1)).toBe(false);
    deck.slides = deck.slides.slice(0, 1);
    expect(canDeleteSlide(deck, 0)).toBe(false);
  });

  it('nextElementZIndex is 1 on an empty slide and max+1 otherwise', () => {
    const deck = createSampleDeck('blank', 'en');
    const slide = deck.slides[0];
    slide.elements = [];
    expect(nextElementZIndex(slide)).toBe(1);
    slide.elements = [createTextElement({ zIndex: 4 }), createTextElement({ zIndex: 9 })];
    expect(nextElementZIndex(slide)).toBe(10);
  });

  describe('applyElementPatch', () => {
    it('merges fields in place but never changes id or kind', () => {
      const el: SlideElement = createTextElement({ x: 10, y: 20, name: 'a' });
      const id = el.id;
      applyElementPatch(el, { x: 99, name: 'b', id: 'hacked', kind: 'shape' } as never);
      expect(el.x).toBe(99);
      expect(el.y).toBe(20);
      expect(el.name).toBe('b');
      expect(el.id).toBe(id);
      expect(el.kind).toBe('text');
    });

    it('undefined removes an optional property', () => {
      const el = createTextElement({ fill: '#ff0000' });
      expect(el.fill).toBe('#ff0000');
      applyElementPatch(el, { fill: undefined });
      expect('fill' in el).toBe(false);
    });

    it('copies object values instead of aliasing the patch', () => {
      const el = createTextElement({ text: 'x' });
      const paragraphs = [{ runs: [{ text: 'patched' }] }];
      applyElementPatch(el, { paragraphs });
      paragraphs[0].runs[0].text = 'mutated later';
      expect(el.paragraphs[0].runs[0].text).toBe('patched');
    });

    it('works for shape specific fields', () => {
      const shape = { kind: 'shape', id: 's', preset: 'rect', fill: '#000', stroke: '#111', strokeWidth: 1, paragraphs: [], verticalAlign: 'middle', x: 0, y: 0, w: 1, h: 1, rotation: 0, opacity: 1, zIndex: 1, animation: 'none', name: 's' } as ShapeElement;
      applyElementPatch(shape, { fill: '#abcdef', rotation: 45 });
      expect(shape.fill).toBe('#abcdef');
      expect(shape.rotation).toBe(45);
    });
  });

  describe('describeSelection', () => {
    it('reports the active slide and the selected id when it exists on that slide', () => {
      const deck = createSampleDeck('pitch', 'en');
      deck.activeSlideIndex = 1;
      const slide = deck.slides[1];
      const el = slide.elements[0];
      expect(describeSelection(deck, el.id)).toEqual({ slideId: slide.id, slideIndex: 1, elementIds: [el.id] });
    });

    it('drops ids that are not on the active slide and clamps a stale slide index', () => {
      const deck = createSampleDeck('pitch', 'en');
      const otherSlideEl = deck.slides[0].elements[0];
      deck.activeSlideIndex = 2;
      expect(describeSelection(deck, otherSlideEl.id).elementIds).toEqual([]);
      deck.activeSlideIndex = 99;
      expect(describeSelection(deck, null).slideIndex).toBe(deck.slides.length - 1);
      deck.activeSlideIndex = -3;
      expect(describeSelection(deck, null).slideIndex).toBe(0);
    });
  });

  it('cloneElementForPaste gives a fresh id, an offset, and a deep copy', () => {
    const el = createTextElement({ x: 10, y: 10, text: 'orig' });
    const copy = cloneElementForPaste(el, 24) as typeof el;
    expect(copy.id).not.toBe(el.id);
    expect(copy.id.startsWith('text-')).toBe(true);
    expect([copy.x, copy.y]).toEqual([34, 34]);
    copy.paragraphs[0].runs[0].text = 'changed';
    expect(el.paragraphs[0].runs[0].text).toBe('orig');
    expect([el.x, el.y]).toEqual([10, 10]);
  });

  it('cloneElementForPaste never repeats an id, even for pastes in the same millisecond', () => {
    const el = createTextElement({});
    const ids = new Set(Array.from({ length: 50 }, () => cloneElementForPaste(el).id));
    expect(ids.size).toBe(50);
  });
});
