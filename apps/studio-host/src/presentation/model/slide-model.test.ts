import { describe, expect, it } from 'vitest';
import { createSampleDeck } from './sample-decks';
import {
  alignElementToSlide,
  applyThemeToDeck,
  createBlankDeck,
  createShapeElement,
  createSlideFromLayout,
  createTextElement,
  DeckHistory,
  deleteSlide,
  duplicateElement,
  duplicateSlide,
  moveSlide,
  reorderElementZ,
  setDeckAspect,
} from './slide-model';
import { getSlideTheme } from './themes';

describe('Presentation slide model & sample decks', () => {
  it('creates slides, duplicates/reorders/deletes slides, and supports 4:3 scaling + undo/redo', () => {
    const deck = createBlankDeck('ko', '테스트.pptx');
    const history = new DeckHistory(20);
    expect(deck.slides).toHaveLength(1);
    expect(deck.slideWidthPt).toBe(960);

    history.push(deck);
    const theme = getSlideTheme(deck.themeId);
    deck.slides.push(createSlideFromLayout('title-content', theme, 'ko', deck.slideWidthPt, deck.slideHeightPt));
    duplicateSlide(deck, 1);
    expect(deck.slides).toHaveLength(3);

    moveSlide(deck, 2, 0);
    expect(deck.activeSlideIndex).toBe(0);

    setDeckAspect(deck, '4:3');
    expect(deck.slideWidthPt).toBe(720);

    deleteSlide(deck, 0);
    expect(deck.slides).toHaveLength(2);

    const undone = history.undo(deck);
    expect(undone).not.toBeNull();
    expect(undone!.slides).toHaveLength(1);
    expect(history.redo(undone!)?.slides).toHaveLength(2);
  });

  it('handles z-order, alignment, duplication, theme switch, and zero third-party branding in sample decks', () => {
    const pitch = createSampleDeck('pitch', 'ko');
    const s = pitch.slides[0];
    const theme = getSlideTheme(pitch.themeId);
    const box = createTextElement({ x: 10, y: 20, w: 120, h: 40, zIndex: 9, text: 'Box' });
    const circle = createShapeElement('ellipse', theme, { x: 40, y: 50, w: 80, h: 80, zIndex: 10 });
    s.elements.push(box, circle);

    const copy = duplicateElement(s, box.id);
    expect(copy).not.toBeNull();
    reorderElementZ(s, box.id, 'front');
    expect(Math.max(...s.elements.map((e) => e.zIndex))).toBe(box.zIndex);

    alignElementToSlide(pitch, s, box.id, 'center');
    expect(box.x).toBe(Math.round((pitch.slideWidthPt - box.w) / 2));

    applyThemeToDeck(pitch, 'midnight');
    expect(pitch.themeId).toBe('midnight');

    const serialized = JSON.stringify([createSampleDeck('pitch', 'ko'), createSampleDeck('report', 'en'), createSampleDeck('lecture', 'ko')]);
    expect(serialized).not.toMatch(/showcraft|deckcraft|gridcraft|wordcraft/i);
  });
});
