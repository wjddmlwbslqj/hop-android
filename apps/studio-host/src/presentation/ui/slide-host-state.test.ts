import { describe, expect, it } from 'vitest';
import { createSampleDeck } from '../model/sample-decks';
import { createTextElement } from '../model/slide-model';
import { createSlideHostState, type SlideHostChange } from './slide-host-state';

const newState = () => createSlideHostState(createSampleDeck('pitch', 'en'));

describe('createSlideHostState', () => {
  it('starts clean with the first slide active and nothing selected', () => {
    const s = newState();
    expect(s.isDirty()).toBe(false);
    expect(s.getDeck().activeSlideIndex).toBe(0);
    expect(s.getSelectedId()).toBeNull();
    expect(s.getSelection().elementIds).toEqual([]);
    expect(s.canUndo()).toBe(false);
  });

  it('beforeMutate snapshots the deck and marks it dirty; undo restores and replaces the deck object', () => {
    const s = newState();
    const original = s.getDeck();
    const before = original.slides[0].elements.length;
    s.beforeMutate();
    original.slides[0].elements.push(createTextElement({}));
    expect(s.isDirty()).toBe(true);
    expect(s.undo()).toBe(true);
    expect(s.getDeck()).not.toBe(original); // deck is REPLACED on undo: never cache it
    expect(s.getDeck().slides[0].elements.length).toBe(before);
    expect(s.isDirty()).toBe(false);
    expect(s.redo()).toBe(true);
    expect(s.getDeck().slides[0].elements.length).toBe(before + 1);
    expect(s.isDirty()).toBe(true);
  });

  it('undo/redo with empty stacks report false and keep the deck', () => {
    const s = newState();
    const deck = s.getDeck();
    expect(s.undo()).toBe(false);
    expect(s.redo()).toBe(false);
    expect(s.getDeck()).toBe(deck);
  });

  it('undo clears the selection (the element may no longer exist)', () => {
    const s = newState();
    const id = s.getSlide().elements[0].id;
    s.setSelectedId(id);
    s.beforeMutate();
    s.undo();
    expect(s.getSelectedId()).toBeNull();
  });

  it('selection: getSelectedElement / getSelection follow the active slide', () => {
    const s = newState();
    const el = s.getSlide().elements[1];
    s.setSelectedId(el.id);
    expect(s.getSelectedElement()).toBe(el);
    expect(s.getSelection()).toEqual({ slideId: s.getSlide().id, slideIndex: 0, elementIds: [el.id] });
    s.setActiveSlide(1);
    expect(s.getSelectedId()).toBeNull();
    expect(s.getSelection().slideIndex).toBe(1);
  });

  it('setActiveSlide clamps, can keep the selection, and reports whether the slide changed', () => {
    const s = newState();
    const id = s.getSlide().elements[0].id;
    s.setSelectedId(id);
    expect(s.setActiveSlide(0, { keepSelection: true })).toBe(false);
    expect(s.getSelectedId()).toBe(id);
    expect(s.setActiveSlide(999)).toBe(true);
    expect(s.getDeck().activeSlideIndex).toBe(s.getDeck().slides.length - 1);
    expect(s.setActiveSlide(-5)).toBe(true);
    expect(s.getDeck().activeSlideIndex).toBe(0);
    expect(s.setActiveSlide(Number.NaN)).toBe(false);
  });

  it('replaceDeck clears history and selection and is clean unless asked otherwise', () => {
    const s = newState();
    s.beforeMutate();
    s.setSelectedId(s.getSlide().elements[0].id);
    const next = createSampleDeck('report', 'en');
    s.replaceDeck(next);
    expect(s.getDeck()).toBe(next);
    expect(s.canUndo()).toBe(false);
    expect(s.getSelectedId()).toBeNull();
    expect(s.isDirty()).toBe(false);
    s.replaceDeck(createSampleDeck('lecture', 'en'), { dirty: true });
    expect(s.isDirty()).toBe(true);
    s.markClean();
    expect(s.isDirty()).toBe(false);
  });

  it('markClean pins the saved version for undo/redo', () => {
    const s = newState();
    s.beforeMutate();
    s.markClean();
    expect(s.isDirty()).toBe(false);
    s.beforeMutate();
    expect(s.isDirty()).toBe(true);
    s.undo();
    expect(s.isDirty()).toBe(false);
  });

  describe('onChange', () => {
    const collect = (s: ReturnType<typeof newState>) => {
      const seen: SlideHostChange[] = [];
      const off = s.onChange((c) => seen.push(c));
      return { seen, off };
    };

    it('settle() emits one edit per mutation, not per beforeMutate call site', () => {
      const s = newState();
      const { seen } = collect(s);
      s.settle(); // nothing pending
      expect(seen).toEqual([]);
      s.beforeMutate();
      s.settle();
      s.settle();
      expect(seen).toEqual([{ reason: 'edit', dirty: true }]);
    });

    it('emits selection, slide, deck and dirty reasons with the current dirty flag', () => {
      const s = newState();
      const { seen } = collect(s);
      s.setSelectedId(s.getSlide().elements[0].id);
      s.setSelectedId(s.getSlide().elements[0].id); // unchanged: no event
      s.setActiveSlide(1);
      s.beforeMutate();
      s.undo();
      s.beforeMutate();
      s.markClean();
      s.markClean(); // already clean: no second event
      expect(seen.map((c) => c.reason)).toEqual(['selection', 'slide', 'deck', 'dirty']);
      expect(seen[2].dirty).toBe(false);
      expect(seen[3].dirty).toBe(false);
    });

    it('notifyEdit emits without touching history (coalesced typing)', () => {
      const s = newState();
      const { seen } = collect(s);
      s.beforeMutate();
      s.notifyEdit();
      s.notifyEdit();
      s.settle(); // already flushed
      expect(seen.map((c) => c.reason)).toEqual(['edit', 'edit']);
      expect(s.undo()).toBe(true);
      expect(s.undo()).toBe(false); // only ONE history step for both notifications
    });

    it('unsubscribe stops delivery and a listener may unsubscribe while being called', () => {
      const s = newState();
      const calls: string[] = [];
      const off1 = s.onChange(() => { calls.push('a'); off1(); });
      s.onChange(() => calls.push('b'));
      s.setActiveSlide(1);
      s.setActiveSlide(0);
      expect(calls).toEqual(['a', 'b', 'b']);
    });
  });

  describe('adoptDeck (pure transforms as ONE history step)', () => {
    it('keeps history and dirty tracking, swaps the deck and undoes back to the old content', () => {
      const s = newState();
      const before = s.getDeck();
      const titleBefore = before.slides[0].title;
      s.beforeMutate();
      s.adoptDeck({ ...before, slides: before.slides.map((sl, i) => (i === 0 ? { ...sl, title: 'changed' } : sl)) });
      s.settle();
      expect(s.getDeck().slides[0].title).toBe('changed');
      expect(s.isDirty()).toBe(true);
      expect(s.undo()).toBe(true);
      expect(s.getDeck().slides[0].title).toBe(titleBefore);
      expect(s.isDirty()).toBe(false);
      expect(s.redo()).toBe(true);
      expect(s.getDeck().slides[0].title).toBe('changed');
    });

    it('keeps the selection while its element is on the active slide and clears it otherwise', () => {
      const s = newState();
      const id = s.getSlide().elements[0].id;
      s.setSelectedId(id);
      s.beforeMutate();
      s.adoptDeck({ ...s.getDeck() });
      expect(s.getSelectedId()).toBe(id);
      s.beforeMutate();
      const d = s.getDeck();
      s.adoptDeck({ ...d, slides: d.slides.map((sl, i) => (i === d.activeSlideIndex ? { ...sl, elements: [] } : sl)) });
      expect(s.getSelectedId()).toBeNull();
    });

    it('emits exactly one edit notification once settled and none before', () => {
      const s = newState();
      const seen: string[] = [];
      s.onChange((c) => seen.push(c.reason));
      s.beforeMutate();
      s.adoptDeck({ ...s.getDeck() });
      expect(seen).toEqual([]);
      s.settle();
      expect(seen).toEqual(['edit']);
    });
  });

  it('respects the history limit', () => {
    const s = createSlideHostState(createSampleDeck('pitch', 'en'), 3);
    for (let i = 0; i < 10; i += 1) s.beforeMutate();
    let undone = 0;
    while (s.undo()) undone += 1;
    expect(undone).toBe(3);
    expect(s.isDirty()).toBe(true); // the saved (initial) version fell off the capped stack
  });

  it('joinNextMutation folds the next mutation of the same task into the last undo step (jr-16)', () => {
    const s = newState();
    const slides = s.getDeck().slides.length;
    s.beforeMutate();
    s.getDeck().slides.push({ ...s.getDeck().slides[0], id: 'new-slide', elements: [] });
    s.joinNextMutation();
    s.beforeMutate();
    s.getDeck().slides[slides].elements.push(createTextElement({}));
    expect(s.undo()).toBe(true);
    expect(s.getDeck().slides.length).toBe(slides);
    expect(s.canUndo()).toBe(false);
  });

  it('an unused join expires at the end of the task and never swallows a later edit', async () => {
    const s = newState();
    s.joinNextMutation();
    await Promise.resolve();
    s.beforeMutate();
    s.getDeck().slides[0].elements.push(createTextElement({}));
    expect(s.canUndo()).toBe(true);
  });

  it('a joined slide + element is clean again after ONE undo, also after a save (dirty tracking matches history)', () => {
    for (const saveFirst of [false, true]) {
      const s = newState();
      if (saveFirst) {
        s.beforeMutate();
        s.getDeck().slides[0].elements.push(createTextElement({}));
        s.markClean();
      }
      const slides = s.getDeck().slides.length;
      s.beforeMutate();
      s.getDeck().slides.push({ ...s.getDeck().slides[0], id: 'joined', elements: [] });
      s.joinNextMutation();
      s.beforeMutate();
      s.getDeck().slides[slides].elements.push(createTextElement({}));
      expect(s.isDirty()).toBe(true);
      expect(s.undo()).toBe(true);
      expect(s.getDeck().slides.length).toBe(slides);
      expect(s.isDirty()).toBe(false);
      expect(s.redo()).toBe(true);
      expect(s.isDirty()).toBe(true);
      expect(s.undo()).toBe(true);
      expect(s.isDirty()).toBe(false);
    }
  });
});

