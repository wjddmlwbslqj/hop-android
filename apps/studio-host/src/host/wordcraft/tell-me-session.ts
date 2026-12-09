/**
 * One opening of the Tell Me palette: the dialog, its selection state and its keyboard. It knows nothing about the
 * command registry, the hosts or focus restoration; `tell-me.ts` hands it the rows and what to do with the choice.
 */
import { t } from '../../hop-i18n';
import type { AppMode } from '../bridges/app-mode';
import { buildMessage, buildShell, paintSections, type PaletteShell } from './tell-me-dom';
import { isComposingKey, trackViewport } from './tell-me-focus';
import { isWorkspaceMode, paletteTextKeys, type PaletteEntry } from './tell-me-modes';
import { buildPaletteSections, firstSelectable, moveSelection } from './tell-me-palette';
import { isTellMeShortcut } from './tell-me-request';

export interface PaletteSessionOptions {
  mode: AppMode;
  entries: readonly PaletteEntry[];
  /** read on every repaint, so a recent id recorded meanwhile shows up */
  recentIds: () => string[];
  onRun(entry: PaletteEntry): void;
  onDismiss(): void;
}

export interface PaletteSession {
  backdrop: HTMLElement;
  focusInput(): void;
  /** detaches what the session registered outside its own DOM (the viewport listeners) */
  dispose(): void;
}

/** The painted list and which row is selected (-1: nothing can run). */
interface PaletteView {
  rows: PaletteEntry[];
  active: number;
  paint(): void;
  move(delta: 1 | -1): void;
}

function createView(options: PaletteSessionOptions, shell: PaletteShell): PaletteView {
  const { mode, entries } = options;
  const { input, results } = shell;
  const texts = paletteTextKeys(mode);
  let buttons: HTMLButtonElement[] = [];

  const view: PaletteView = {
    rows: [],
    active: -1,
    paint() {
      const sections = buildPaletteSections({ mode, query: input.value, entries, recentIds: options.recentIds() });
      const painted = paintSections(results, sections, mode);
      view.rows = painted.rows;
      buttons = painted.buttons;
      buttons.forEach((button, index) => button.addEventListener('click', () => options.onRun(view.rows[index])));
      const hasQuery = input.value.trim() !== '';
      if (view.rows.length === 0 && (hasQuery || isWorkspaceMode(mode))) {
        results.appendChild(buildMessage(t(hasQuery ? texts.noResults : 'hop.tellMeModes.empty')));
      }
      select(firstSelectable(view.rows));
    },
    move(delta) {
      if (view.rows.length > 0) select(moveSelection(view.rows, view.active, delta));
    },
  };

  function select(index: number): void {
    view.active = index;
    buttons.forEach((button, i) => {
      button.classList.toggle('is-selected', i === index);
      button.setAttribute('aria-selected', String(i === index));
    });
    const active = buttons[index];
    if (active) input.setAttribute('aria-activedescendant', active.id);
    else input.removeAttribute('aria-activedescendant');
    active?.scrollIntoView?.({ block: 'nearest' });
  }

  return view;
}

/** Workspace palettes keep the focus in the input: Tab stays put, and Ctrl+K / Alt+Q (also on a Korean layout) only re-select. */
function keepFocusInside(e: KeyboardEvent, input: HTMLInputElement): void {
  if (e.key === 'Tab') {
    e.preventDefault();
  } else if (isTellMeShortcut(e)) {
    e.preventDefault();
    input.select();
  }
}

export function createPaletteSession(options: PaletteSessionOptions): PaletteSession {
  const workspace = isWorkspaceMode(options.mode);
  const shell = buildShell(options.mode);
  const { backdrop, dialog, input } = shell;
  const view = createView(options, shell);
  let composing = false;

  dialog.addEventListener('keydown', (e) => {
    // A workspace owns its own shortcuts (Ctrl+Z, Delete, F5 ...): none of them may fire behind the open palette.
    if (workspace) e.stopPropagation();
    if (isComposingKey(e, composing)) return;
    if (e.key === 'Escape') {
      e.preventDefault();
      options.onDismiss();
    } else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault();
      view.move(e.key === 'ArrowDown' ? 1 : -1);
    } else if (e.key === 'Enter') {
      const chosen = view.rows[view.active];
      if (!chosen?.enabled) return;
      e.preventDefault();
      options.onRun(chosen);
    } else if (workspace) {
      keepFocusInside(e, input);
    }
  });
  input.addEventListener('input', view.paint);
  input.addEventListener('compositionstart', () => { composing = true; });
  input.addEventListener('compositionend', () => { composing = false; });
  backdrop.addEventListener('click', (e) => {
    if (e.target === backdrop) options.onDismiss();
  });

  let detachViewport: (() => void) | null = null;
  if (workspace) {
    dialog.addEventListener('keyup', (e) => e.stopPropagation());
    // Clicking padding or a row must not pull the focus (and the soft keyboard) out of the input.
    dialog.addEventListener('mousedown', (e) => {
      if (e.target !== input) e.preventDefault();
    });
    detachViewport = trackViewport(backdrop);
  }
  view.paint();

  return { backdrop, focusInput: () => input.focus(), dispose: () => detachViewport?.() };
}
