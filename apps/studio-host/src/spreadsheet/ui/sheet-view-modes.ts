import { t } from '../../hop-i18n';
import type { SheetHostContext } from './sheet-host-context';
import type { SheetViewModeListener, SheetViewModeState } from './sheet-host-types';

/**
 * Dark and focus mode of the spreadsheet workspace. Both are plain attributes on the sheet root
 * (`data-view-dark`, `data-view-focus`) that `styles/sheet-view-modes.css` reacts to, so leaving a
 * mode removes every trace of it: no inline styles, no stored sizes. Focus mode additionally tags
 * `#studio-root` (`data-sheet-focus`) so the app's own menu bar can step aside; hiding the workspace
 * or destroying it removes that tag again.
 */
export interface SheetViewModesController {
  /** "Exit focus mode" button (inside the sheet root, only shown in focus mode). */
  exitButton: HTMLButtonElement;
  isDark(): boolean;
  isFocus(): boolean;
  setDark(enabled: boolean): void;
  setFocus(enabled: boolean): void;
  onChange(listener: SheetViewModeListener): () => void;
  destroy(): void;
}

/** The app-wide dark theme is on (upstream sets `data-theme-effective` on `<html>`). */
export function isGlobalDarkTheme(): boolean {
  return document.documentElement.dataset.themeEffective === 'dark';
}

/** The grid is painted on the dark surface: sheet dark mode, or the app-wide dark theme. */
export function isSheetDark(ctx: SheetHostContext): boolean {
  return ctx.state.darkMode || isGlobalDarkTheme();
}

function createExitButton(): HTMLButtonElement {
  const button = document.createElement('button');
  button.type = 'button';
  button.className = 'hop-sh-focus-exit';
  button.dataset.shAction = 'exit-focus';
  button.textContent = `✕ ${t('hop.sheetView.exitFocus')}`;
  button.title = t('hop.sheetView.exitFocusTip');
  button.setAttribute('aria-label', t('hop.sheetView.exitFocus'));
  button.hidden = true;
  return button;
}

/** Esc leaves focus mode unless it belongs to something else: a cell edit, a text field, a popup, IME. */
function escapeMeansExitFocus(ctx: SheetHostContext, e: KeyboardEvent): boolean {
  if (e.key !== 'Escape' || e.defaultPrevented || e.isComposing || e.keyCode === 229) return false;
  if (ctx.state.editing) return false;
  const target = e.target instanceof Element ? e.target : null;
  if (target?.closest('input, textarea, select, [contenteditable="true"]')) return false;
  return !ctx.root.querySelector('.hop-sh-filter-popup');
}

/** Listener registry plus the ribbon sync: one `notify()` after every state change. */
function createNotifier(ctx: SheetHostContext) {
  const listeners = new Set<SheetViewModeListener>();
  const snapshot = (): SheetViewModeState => ({ dark: ctx.state.darkMode, focus: ctx.state.focusMode });
  return {
    notify() {
      ctx.parts.ribbon?.syncViewModes(snapshot());
      for (const listener of [...listeners]) {
        try {
          listener(snapshot());
        } catch {
          // A faulty observer must not break the toggle.
        }
      }
    },
    onChange(listener: SheetViewModeListener) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
    clear: () => listeners.clear(),
  };
}

/** Sets or clears the focus flags on the sheet root and on the app root (menu bar). */
function applyFocusFlags(ctx: SheetHostContext, enabled: boolean): void {
  if (enabled) {
    ctx.root.dataset.viewFocus = 'true';
    if (ctx.studioRoot) ctx.studioRoot.dataset.sheetFocus = 'true';
  } else {
    delete ctx.root.dataset.viewFocus;
    if (ctx.studioRoot) delete ctx.studioRoot.dataset.sheetFocus;
  }
}

/**
 * Wires the two modes. `setFocus` ignores enabling while the workspace is hidden (no chrome to hide,
 * and the flag would leak into the next show()); it re-renders the grid synchronously because the
 * grid is virtualized and must paint the rows its new box can show right away.
 */
export function createSheetViewModes(ctx: SheetHostContext): SheetViewModesController {
  const { state, root } = ctx;
  const exitButton = createExitButton();
  const { notify, onChange, clear } = createNotifier(ctx);

  const onEscape = (e: KeyboardEvent) => {
    if (!escapeMeansExitFocus(ctx, e)) return;
    e.preventDefault();
    e.stopPropagation();
    setFocus(false);
  };

  function setDark(enabled: boolean): void {
    if (state.darkMode === enabled) return;
    state.darkMode = enabled;
    if (enabled) root.dataset.viewDark = 'true';
    else delete root.dataset.viewDark;
    ctx.parts.grid?.render();
    notify();
  }

  function setFocus(enabled: boolean): void {
    if ((enabled && !state.visible) || state.focusMode === enabled) return;
    state.focusMode = enabled;
    exitButton.hidden = !enabled;
    applyFocusFlags(ctx, enabled);
    if (enabled) document.addEventListener('keydown', onEscape, true);
    else document.removeEventListener('keydown', onEscape, true);
    ctx.parts.grid?.render();
    ctx.parts.grid?.scrollEl.focus({ preventScroll: true });
    notify();
  }

  exitButton.addEventListener('click', () => setFocus(false));

  return {
    exitButton,
    isDark: () => state.darkMode,
    isFocus: () => state.focusMode,
    setDark,
    setFocus,
    onChange,
    destroy() {
      document.removeEventListener('keydown', onEscape, true);
      applyFocusFlags(ctx, false);
      clear();
      exitButton.remove();
    },
  };
}
