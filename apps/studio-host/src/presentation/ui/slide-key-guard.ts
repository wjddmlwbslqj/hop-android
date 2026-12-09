/**
 * Which keyboard targets own their keys? The slide host listens on `window`, so Delete / Ctrl+Z / Ctrl+C / Ctrl+V
 * typed into a text field, a contenteditable or the embedded side sheet (`.hop-ts-pane`) must never reach the deck.
 * Duck-typed so it can be unit-tested without a DOM.
 */
export interface KeyTargetLike {
  tagName?: string;
  isContentEditable?: boolean;
  getAttribute?(name: string): string | null;
  closest?(selector: string): unknown;
}

const NATIVE_EDITABLE_TAGS = new Set(['INPUT', 'TEXTAREA', 'SELECT']);

/** Containers whose descendants handle their own keys (side sheets, contenteditable hosts, ARIA text boxes). */
export const KEY_OWNER_SELECTOR = [
  '.hop-ts-pane',
  '[contenteditable=""]',
  '[contenteditable="true"]',
  '[contenteditable="plaintext-only"]',
  '[role="textbox"]',
].join(',');

export function shouldIgnoreKeyTarget(target: KeyTargetLike | null | undefined): boolean {
  if (!target) return false;
  if (target.tagName && NATIVE_EDITABLE_TAGS.has(target.tagName.toUpperCase())) return true;
  if (target.isContentEditable) return true;
  if (target.getAttribute?.('role') === 'textbox') return true;
  return Boolean(target.closest?.(KEY_OWNER_SELECTOR));
}

/** Keydown events fired while an IME composes must not trigger shortcuts either. */
export function isComposingKeyEvent(e: { isComposing?: boolean; keyCode?: number }): boolean {
  return Boolean(e.isComposing) || e.keyCode === 229;
}

/** An open modal dialog (print, export, statistics, Tell Me …): while one is open no deck shortcut may run. */
export const MODAL_OPEN_SELECTOR = '[aria-modal="true"], .hop-sl-modal-backdrop, .hop-sl-dialog-backdrop';

export interface ModalRootLike {
  querySelector(selector: string): unknown;
}

export function isSlideModalOpen(root: ModalRootLike | null | undefined): boolean {
  return Boolean(root?.querySelector(MODAL_OPEN_SELECTOR));
}
