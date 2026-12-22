/**
 * Workspace shortcuts (find / replace / print) listen on `window` so they work wherever focus sits in the
 * workspace, including after a menu click left it on `document.body`. Dialogs, the embedded side sheet and the
 * presenter keep their own Ctrl+F / Ctrl+H / Ctrl+P: a key typed inside one of these never reaches the workspace.
 */
export const WORKSPACE_KEY_OWNERS = [
  '.hop-ts-pane',
  '.hop-sl-modal-backdrop',
  '.hop-sl-dialog-backdrop',
  '.modal-overlay',
  '[role="dialog"]',
  '[aria-modal="true"]',
  '#hop-slide-presenter',
  '#hop-tell-me-backdrop',
].join(', ');

interface ClosestLike {
  closest?(selector: string): unknown;
}

export function isWorkspaceKeyOwned(target: EventTarget | null): boolean {
  return Boolean((target as ClosestLike | null)?.closest?.(WORKSPACE_KEY_OWNERS));
}

/** Letter test that also holds on a Korean layout, where `key` is a jamo but `code` is still `KeyF`. */
export function isLetterKey(e: Pick<KeyboardEvent, 'key' | 'code'>, letter: string): boolean {
  return e.key.toLowerCase() === letter || e.code === `Key${letter.toUpperCase()}`;
}
