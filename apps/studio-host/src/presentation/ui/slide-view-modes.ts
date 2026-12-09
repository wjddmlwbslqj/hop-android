/**
 * Dark and focus mode of the slide workspace (the same pattern as the sheet's `sheet-view-modes.ts`).
 *
 * Both modes are plain attributes on the workspace root (`data-view-dark`, `data-view-focus`) that
 * `styles/slide-view-modes.css` reacts to: leaving a mode removes every trace of it (no inline styles, no stored
 * sizes) and the attributes ARE the state. Focus mode additionally tags `#studio-root` (`data-slide-focus`) so the
 * app's own menu bar steps aside; hiding the workspace or destroying it removes that tag again.
 *
 * Slide pages and thumbnails are drawings of the deck theme: dark mode only changes the chrome around them.
 *
 * Esc leaves focus mode, one layer at a time, and never steals the key from anything that owns it: the presenter,
 * an open find bar (closed first), inline text / table-cell editing, any text field, the c1 side sheet, dialogs and
 * an IME composition.
 */
import { t } from '../../hop-i18n';
import { isComposingKeyEvent, shouldIgnoreKeyTarget, type KeyTargetLike } from './slide-key-guard';

export interface SlideViewModeState {
  dark: boolean;
  focus: boolean;
}

export type SlideViewModeListener = (state: SlideViewModeState) => void;

export interface SlideViewModesDeps {
  /** `section#hop-slide-workspace` */
  root: HTMLElement;
  studioRoot: () => HTMLElement | null;
  /** the workspace is shown (focus mode cannot be entered while it is hidden) */
  isVisible: () => boolean;
  /** the full-screen presenter is open: it owns every key */
  isPresenterOpen: () => boolean;
  isFindOpen: () => boolean;
  closeFind: () => void;
  /** hand the keyboard back to the slide canvas after leaving focus mode */
  focusCanvas?: () => void;
}

export interface SlideViewModesController {
  /** strip with the "Exit focus mode" button: first child of the workspace, only shown in focus mode */
  exitBar: HTMLElement;
  exitButton: HTMLButtonElement;
  isDark(): boolean;
  isFocus(): boolean;
  setDark(enabled: boolean): void;
  setFocus(enabled: boolean): void;
  /** flips the mode; for focus: false when it could not be entered (workspace hidden) */
  toggleDark(): boolean;
  toggleFocus(): boolean;
  onChange(listener: SlideViewModeListener): () => void;
  /** workspace hidden: focus mode must not outlive the workspace (the menu bar would stay hidden) */
  onHide(): void;
  destroy(): void;
}

/** Containers whose Esc is theirs: dialogs, modal backdrops, the presenter and the find bar. */
const ESC_OWNER_SELECTOR = '.hop-sl-modal-backdrop, [role="dialog"], [aria-modal="true"], #hop-slide-presenter, .hop-sf-bar';

export interface EscapeKeyLike {
  key: string;
  defaultPrevented?: boolean;
  isComposing?: boolean;
  keyCode?: number;
  target?: KeyTargetLike | null;
}

/** What an Esc keydown means while focus mode is on. `none`: not ours; `close-find`: the open find bar goes first. */
export type FocusEscapeAction = 'none' | 'close-find' | 'exit-focus';

export function focusEscapeAction(e: EscapeKeyLike, ctx: { presenterOpen: boolean; findOpen: boolean }): FocusEscapeAction {
  if (e.key !== 'Escape' || e.defaultPrevented || isComposingKeyEvent(e)) return 'none';
  if (ctx.presenterOpen) return 'none';
  const target = e.target ?? null;
  if (shouldIgnoreKeyTarget(target) || target?.closest?.(ESC_OWNER_SELECTOR)) return 'none';
  return ctx.findOpen ? 'close-find' : 'exit-focus';
}

function createExitBar(): { bar: HTMLElement; button: HTMLButtonElement } {
  const bar = document.createElement('div');
  bar.className = 'hop-sl-focus-bar';
  bar.hidden = true;
  const button = document.createElement('button');
  button.type = 'button';
  button.className = 'hop-sl-focus-exit';
  button.dataset.slAction = 'exit-focus';
  button.textContent = `✕ ${t('hop.slideView.exitFocus')}`;
  button.title = t('hop.slideView.exitFocusTip');
  button.setAttribute('aria-label', t('hop.slideView.exitFocus'));
  bar.append(button);
  return { bar, button };
}

export function createSlideViewModes(deps: SlideViewModesDeps): SlideViewModesController {
  const { root } = deps;
  const { bar, button } = createExitBar();
  const listeners = new Set<SlideViewModeListener>();

  const isDark = () => root.dataset.viewDark === 'true';
  const isFocus = () => root.dataset.viewFocus === 'true';
  const snapshot = (): SlideViewModeState => ({ dark: isDark(), focus: isFocus() });
  const notify = () => {
    for (const listener of [...listeners]) {
      try {
        listener(snapshot());
      } catch {
        // A faulty observer must not break the toggle.
      }
    }
  };

  const setStudioFlag = (enabled: boolean) => {
    const studio = deps.studioRoot();
    if (!studio) return;
    if (enabled) studio.dataset.slideFocus = 'true';
    else delete studio.dataset.slideFocus;
  };

  const onEscape = (e: KeyboardEvent) => {
    const keyLike: EscapeKeyLike = {
      key: e.key,
      defaultPrevented: e.defaultPrevented,
      isComposing: e.isComposing,
      keyCode: e.keyCode,
      target: e.target as KeyTargetLike | null,
    };
    const action = focusEscapeAction(keyLike, { presenterOpen: deps.isPresenterOpen(), findOpen: deps.isFindOpen() });
    if (action === 'none') return;
    e.preventDefault();
    e.stopPropagation();
    if (action === 'close-find') deps.closeFind();
    else setFocus(false);
  };

  function setDark(enabled: boolean): void {
    if (isDark() === enabled) return;
    if (enabled) root.dataset.viewDark = 'true';
    else delete root.dataset.viewDark;
    notify();
  }

  function setFocus(enabled: boolean): void {
    if ((enabled && !deps.isVisible()) || isFocus() === enabled) return;
    if (enabled) {
      root.dataset.viewFocus = 'true';
      document.addEventListener('keydown', onEscape, true);
    } else {
      delete root.dataset.viewFocus;
      document.removeEventListener('keydown', onEscape, true);
    }
    bar.hidden = !enabled;
    setStudioFlag(enabled);
    // the canvas column changes size: the host's ResizeObserver fits the slide again
    if (!enabled) deps.focusCanvas?.();
    notify();
  }

  button.addEventListener('click', () => setFocus(false));

  return {
    exitBar: bar,
    exitButton: button,
    isDark,
    isFocus,
    setDark,
    setFocus,
    toggleDark() {
      setDark(!isDark());
      return true;
    },
    toggleFocus() {
      const next = !isFocus();
      setFocus(next);
      return isFocus() === next;
    },
    onChange(listener) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
    onHide: () => setFocus(false),
    destroy() {
      document.removeEventListener('keydown', onEscape, true);
      delete root.dataset.viewFocus;
      setStudioFlag(false);
      listeners.clear();
      bar.remove();
    },
  };
}
