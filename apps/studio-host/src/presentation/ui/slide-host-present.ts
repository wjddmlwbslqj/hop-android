/**
 * Presenter lifecycle of the slide host: at most one presenter overlay, and the active slide follows what is shown.
 */
import type { SlideHostState } from './slide-host-state';
import { openSlidePresenter } from './slide-presenter';

export interface PresenterControl {
  /** open the presenter from the first or from the current slide (replaces a running one) */
  launch(fromCurrent: boolean): void;
  close(): void;
  isOpen(): boolean;
}

export function createPresenterControl(state: SlideHostState, sync: () => void): PresenterControl {
  let closeFn: (() => void) | null = null;

  const control: PresenterControl = {
    launch(fromCurrent) {
      control.close();
      const deck = state.getDeck();
      closeFn = openSlidePresenter({
        deck,
        startIndex: fromCurrent ? deck.activeSlideIndex : 0,
        onSlideChange: (idx) => { state.setActiveSlide(idx, { keepSelection: true }); sync(); },
        onExit: () => { closeFn = null; },
      });
    },
    close() {
      closeFn?.();
    },
    isOpen: () => closeFn !== null,
  };
  return control;
}
