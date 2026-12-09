/**
 * Keyboard focus around the slide side sheet:
 *
 *  - jr-13: the control that opened the sheet gets the focus back when the sheet closes (else the canvas viewport);
 *  - slide-08: one Esc ladder. The pane isolates its keys from the host, so focus mode never saw an Esc typed in the
 *    grid. Esc in the pane (no cell editor / text field owns it) now closes an unedited sheet, or leaves an edited one
 *    open and moves the focus out (nothing is discarded); the next Esc reaches the canvas and leaves focus mode.
 */
import { isComposingKeyEvent } from './slide-key-guard';

export type SideSheetEscapeAction = 'none' | 'close' | 'leave';

export interface SideSheetEscapeInput {
  key: string;
  defaultPrevented?: boolean;
  isComposing?: boolean;
  keyCode?: number;
  /** the key went to a text field (cell editor, formula bar, number input): Esc is that field's */
  targetIsTextEntry: boolean;
  /** the sheet holds user edits: closing would discard them */
  edited: boolean;
}

export function sideSheetEscapeAction(e: SideSheetEscapeInput): SideSheetEscapeAction {
  if (e.key !== 'Escape' || e.defaultPrevented || isComposingKeyEvent(e) || e.targetIsTextEntry) return 'none';
  return e.edited ? 'leave' : 'close';
}

const TEXT_ENTRY = 'input, textarea, select, [contenteditable=""], [contenteditable="true"], [role="textbox"]';

export interface SideSheetFocusOptions {
  pane: HTMLElement;
  isEdited(): boolean;
  close(): void;
  /** where the focus goes when the opener is gone (the canvas viewport) */
  fallback: HTMLElement | null;
}

export interface SideSheetFocus {
  /** give the focus back (opener, else fallback) when it was inside the pane or is lost */
  restore(): void;
  stop(): void;
}

function focusable(el: HTMLElement | null): el is HTMLElement {
  return Boolean(el && el.isConnected && !(el as HTMLButtonElement).disabled && el.getClientRects().length > 0);
}

export function trackSideSheetFocus(options: SideSheetFocusOptions): SideSheetFocus {
  const { pane } = options;
  const active = document.activeElement;
  const opener = active instanceof HTMLElement && active !== document.body && !pane.contains(active) ? active : null;

  const restore = () => {
    const now = document.activeElement;
    const lost = !now || now === document.body || pane.contains(now) || !now.isConnected;
    if (!lost) return;
    const target = focusable(opener) ? opener : options.fallback;
    target?.focus({ preventScroll: true });
  };

  const onKey = (e: KeyboardEvent) => {
    const target = e.target instanceof Element ? e.target : null;
    const action = sideSheetEscapeAction({
      key: e.key,
      defaultPrevented: e.defaultPrevented,
      isComposing: e.isComposing,
      keyCode: e.keyCode,
      targetIsTextEntry: Boolean(target?.closest(TEXT_ENTRY)),
      edited: options.isEdited(),
    });
    if (action === 'none') return;
    e.preventDefault();
    if (action === 'close') options.close();
    else restore();
  };
  pane.addEventListener('keydown', onKey);

  return { restore, stop: () => pane.removeEventListener('keydown', onKey) };
}
