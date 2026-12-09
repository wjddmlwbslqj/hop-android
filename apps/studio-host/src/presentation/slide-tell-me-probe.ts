import type { ActionNeed, ActionProbe } from '../host/wordcraft/tell-me-modes';
import type { PresentationHostController } from './ui/slide-host-types';

/** The slice of the slide host the palette reads; structural so tests can pass a small fake. */
export type SlideProbeHost = Pick<PresentationHostController, 'getDeck' | 'getSelection' | 'getReadAloudState'>;

/**
 * Answers the preconditions of slide actions from the live deck. Never caches a deck or element (undo replaces them):
 * everything is read once per palette opening and memoized per need. A host that throws never breaks the palette.
 */
export function createSlideProbe(host: SlideProbeHost | null | undefined): ActionProbe {
  const memo = new Map<ActionNeed, boolean>();

  const answer = (need: ActionNeed): boolean => {
    if (!host) return true;
    const deck = host.getDeck();
    const selection = host.getSelection();
    const selectedId = selection.elementIds[0];
    const selected = selectedId ? deck.slides[selection.slideIndex]?.elements.find((el) => el.id === selectedId) : undefined;
    switch (need) {
      case 'object':
        return Boolean(selected);
      case 'text-object':
        return selected?.kind === 'text' || selected?.kind === 'shape';
      case 'next-slide':
        return selection.slideIndex < deck.slides.length - 1;
      case 'prev-slide':
        return selection.slideIndex > 0;
      case 'many-slides':
        return deck.slides.length > 1;
      case 'reading':
        return host.getReadAloudState().visible;
      default:
        return true;
    }
  };

  return (need) => {
    const known = memo.get(need);
    if (known !== undefined) return known;
    let result: boolean;
    try {
      result = answer(need);
    } catch {
      result = true;
    }
    memo.set(need, result);
    return result;
  };
}
