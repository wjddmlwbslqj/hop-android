import { describe, expect, it, vi } from 'vitest';
import { createBlankDeck, createSlideFromLayout, createTextElement, type PresentationDeck } from './model/slide-model';
import { getSlideTheme } from './model/themes';
import { createSlideProbe, type SlideProbeHost } from './slide-tell-me-probe';
import type { ActionNeed } from '../host/wordcraft/tell-me-modes';

function deckWithSlides(count: number): PresentationDeck {
  const deck = createBlankDeck('en');
  const theme = getSlideTheme(deck.themeId);
  deck.slides = Array.from({ length: count }, () => createSlideFromLayout('blank', theme, 'en'));
  return deck;
}

function fakeHost(deck: PresentationDeck, slideIndex: number, elementIds: string[], reading = false): SlideProbeHost {
  return {
    getDeck: () => deck,
    getSelection: () => ({ slideId: deck.slides[slideIndex]?.id ?? '', slideIndex, elementIds }),
    getReadAloudState: () => ({ visible: reading }) as ReturnType<SlideProbeHost['getReadAloudState']>,
  };
}

const NEEDS: ActionNeed[] = ['object', 'text-object', 'next-slide', 'prev-slide', 'many-slides', 'reading'];

describe('slide Tell Me probe', () => {
  it('says "no" to every need on a one-slide deck with nothing selected', () => {
    const probe = createSlideProbe(fakeHost(deckWithSlides(1), 0, []));
    for (const need of NEEDS) expect(probe(need), need).toBe(false);
  });

  it('answers the navigation needs from the slide index', () => {
    const deck = deckWithSlides(3);
    const first = createSlideProbe(fakeHost(deck, 0, []));
    const middle = createSlideProbe(fakeHost(deck, 1, []));
    const last = createSlideProbe(fakeHost(deck, 2, []));
    expect([first('next-slide'), first('prev-slide'), first('many-slides')]).toEqual([true, false, true]);
    expect([middle('next-slide'), middle('prev-slide')]).toEqual([true, true]);
    expect([last('next-slide'), last('prev-slide')]).toEqual([false, true]);
  });

  it('answers the object needs from the selected element, text-like or not', () => {
    const deck = deckWithSlides(1);
    const text = createTextElement({ text: 'hello' });
    deck.slides[0].elements.push(text);
    const selected = createSlideProbe(fakeHost(deck, 0, [text.id]));
    expect(selected('object')).toBe(true);
    expect(selected('text-object')).toBe(true);
    // a stale id (the element was deleted by undo) is "nothing selected"
    const stale = createSlideProbe(fakeHost(deck, 0, ['gone']));
    expect(stale('object')).toBe(false);
    expect(stale('text-object')).toBe(false);
  });

  it('reads the read-aloud state', () => {
    expect(createSlideProbe(fakeHost(deckWithSlides(1), 0, [], true))('reading')).toBe(true);
    expect(createSlideProbe(fakeHost(deckWithSlides(1), 0, [], false))('reading')).toBe(false);
  });

  it('memoizes per need: the host is read at most once per need for one palette opening', () => {
    const deck = deckWithSlides(2);
    const host = fakeHost(deck, 0, []);
    const getDeck = vi.spyOn(host, 'getDeck');
    const probe = createSlideProbe(host);
    probe('many-slides');
    probe('many-slides');
    probe('many-slides');
    expect(getDeck).toHaveBeenCalledTimes(1);
  });

  it('is permissive when there is no host or the host throws (the host explains itself when the action runs)', () => {
    for (const need of NEEDS) expect(createSlideProbe(null)(need), need).toBe(true);
    const throwing: SlideProbeHost = {
      getDeck: () => {
        throw new Error('boom');
      },
      getSelection: () => ({ slideId: '', slideIndex: 0, elementIds: [] }),
      getReadAloudState: () => ({ visible: false }) as ReturnType<SlideProbeHost['getReadAloudState']>,
    };
    expect(createSlideProbe(throwing)('object')).toBe(true);
  });
});
