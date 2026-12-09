/**
 * "Dark mode" / "Focus mode" toggle buttons of the slide ribbon's Show tab. The buttons only exist when the host
 * provides the callbacks; `sync` mirrors the mode state (is-active + aria-pressed) after every change.
 */
import { t } from '../../hop-i18n';
import type { SlideViewModeState } from './slide-view-modes';

export interface SlideViewButtonCallbacks {
  onToggleDarkMode?(): void;
  onToggleFocusMode?(): void;
}

export interface SlideViewButtons {
  elements: HTMLButtonElement[];
  sync(state: SlideViewModeState): void;
}

function toggleButton(label: string, tip: string, action: string, fn: () => void): HTMLButtonElement {
  const b = document.createElement('button');
  b.type = 'button';
  b.className = 'hop-sl-btn';
  b.dataset.slAction = action;
  b.textContent = label;
  b.title = tip;
  b.setAttribute('aria-pressed', 'false');
  b.addEventListener('click', fn);
  return b;
}

export function createSlideViewButtons(cb: SlideViewButtonCallbacks): SlideViewButtons {
  const dark = cb.onToggleDarkMode
    ? toggleButton(`🌙 ${t('hop.slideView.darkMode')}`, t('hop.slideView.darkModeTip'), 'dark-mode', cb.onToggleDarkMode)
    : null;
  const focus = cb.onToggleFocusMode
    ? toggleButton(`⛶ ${t('hop.slideView.focusMode')}`, t('hop.slideView.focusModeTip'), 'focus-mode', cb.onToggleFocusMode)
    : null;
  const mirror = (button: HTMLButtonElement | null, on: boolean) => {
    if (!button) return;
    button.classList.toggle('is-active', on);
    button.setAttribute('aria-pressed', String(on));
  };
  return {
    elements: [dark, focus].filter((b): b is HTMLButtonElement => b !== null),
    sync(state) {
      mirror(dark, state.dark);
      mirror(focus, state.focus);
    },
  };
}
