/**
 * Focus handling of the Tell Me palette. A workspace palette hands the focus back (grid cell, slide canvas) so the next
 * key press lands where the user was; the document palette never did and still does not.
 */
import type { AppMode } from '../bridges/app-mode';
import { WORKSPACE_FOCUS_SELECTORS, isWorkspaceMode } from './tell-me-modes';

function canTake(element: HTMLElement | null | undefined): element is HTMLElement {
  return Boolean(element && element.isConnected && typeof element.focus === 'function');
}

/**
 * Focuses the element the palette was opened from; when that is gone (a cell editor that closed, a removed inline
 * editor) or refuses the focus (hidden), the workspace element of `mode`.
 */
export function restoreFocus(mode: AppMode, previous: Element | null): void {
  if (!isWorkspaceMode(mode)) return;
  const fallback = document.querySelector<HTMLElement>(WORKSPACE_FOCUS_SELECTORS[mode]);
  const origin = previous && previous !== document.body ? (previous as HTMLElement) : null;
  for (const candidate of [origin, fallback]) {
    if (!canTake(candidate)) continue;
    candidate.focus({ preventScroll: true });
    if (document.activeElement === candidate) return;
  }
}

/**
 * After a command ran: when it left the focus nowhere (it hid the element the focus had been given back to, e.g.
 * committing a cell edit), park it on the workspace so keyboard shortcuts keep working. A command that moved the focus
 * itself (find bar, dialogs) is left alone.
 */
export function settleFocus(mode: AppMode): void {
  if (!isWorkspaceMode(mode)) return;
  const active = document.activeElement;
  if (active && active !== document.body && active !== document.documentElement) return;
  restoreFocus(mode, null);
}

/** Keeps the dialog inside the visible area while the soft keyboard is up (CSS reads the two custom properties). */
export function trackViewport(backdrop: HTMLElement): () => void {
  const viewport = window.visualViewport;
  if (!viewport) return () => undefined;
  const sync = () => {
    backdrop.style.setProperty('--hop-tm-vv-h', `${Math.round(viewport.height)}px`);
    backdrop.style.setProperty('--hop-tm-vv-top', `${Math.round(viewport.offsetTop)}px`);
  };
  sync();
  viewport.addEventListener('resize', sync);
  viewport.addEventListener('scroll', sync);
  return () => {
    viewport.removeEventListener('resize', sync);
    viewport.removeEventListener('scroll', sync);
  };
}

/** Keys that belong to an IME composition (Chrome flags them, Safari only reports keyCode 229). */
export function isComposingKey(e: KeyboardEvent, composing: boolean): boolean {
  return composing || e.isComposing || e.keyCode === 229;
}
