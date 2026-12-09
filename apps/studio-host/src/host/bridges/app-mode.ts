/**
 * Single read-only source for "which workspace is on screen".
 *
 * `#studio-root[data-app-mode]` already has three writers (sheet host, slide host and main.ts
 * `syncAppSwitcherUi`). Nothing here writes the attribute: this module only READS it and re-publishes
 * changes through a MutationObserver, so it is writer-agnostic. Subscribers use `onAppModeChange`
 * (or listen to the `hop-app-mode-changed` window event directly).
 */
export type AppMode = 'document' | 'spreadsheet' | 'presentation';

export const APP_MODE_CHANGED_EVENT = 'hop-app-mode-changed';

export interface AppModeChange {
  mode: AppMode;
  previous: AppMode;
}

/** Pure: unknown/missing attribute values fall back to the document workspace. */
export function parseAppMode(raw: string | null | undefined): AppMode {
  return raw === 'spreadsheet' || raw === 'presentation' ? raw : 'document';
}

type RootLike = Pick<HTMLElement, 'dataset'>;

function defaultRoot(): HTMLElement | null {
  return typeof document === 'undefined' ? null : document.getElementById('studio-root');
}

export function getAppMode(root: RootLike | null | undefined = defaultRoot()): AppMode {
  return parseAppMode(root?.dataset.appMode);
}

export function isDocumentMode(root?: RootLike | null): boolean {
  return getAppMode(root) === 'document';
}

interface ObserverState {
  observer: MutationObserver;
  last: AppMode;
  root: HTMLElement;
}

let active: ObserverState | null = null;

function publish(change: AppModeChange): void {
  window.dispatchEvent(new CustomEvent<AppModeChange>(APP_MODE_CHANGED_EVENT, { detail: change }));
}

/**
 * Starts (once) the observer that turns attribute writes into `hop-app-mode-changed` events.
 * Idempotent. Returns a stop function (mainly for tests and hot reload).
 */
export function startAppModeObserver(root: HTMLElement | null = defaultRoot()): () => void {
  if (!root || typeof MutationObserver === 'undefined') return () => undefined;
  if (active && active.root === root) return () => stopAppModeObserver();
  stopAppModeObserver();
  const state: ObserverState = {
    root,
    last: getAppMode(root),
    observer: new MutationObserver(() => {
      const mode = getAppMode(root);
      if (mode === state.last) return;
      const previous = state.last;
      state.last = mode;
      publish({ mode, previous });
    }),
  };
  state.observer.observe(root, { attributes: true, attributeFilter: ['data-app-mode'] });
  active = state;
  return () => stopAppModeObserver();
}

export function stopAppModeObserver(): void {
  active?.observer.disconnect();
  active = null;
}

/** Subscribes to workspace switches. Starts the shared observer on first use. */
export function onAppModeChange(callback: (change: AppModeChange) => void): () => void {
  startAppModeObserver();
  const listener = (event: Event) => {
    const detail = (event as CustomEvent<AppModeChange>).detail;
    if (detail) callback(detail);
  };
  window.addEventListener(APP_MODE_CHANGED_EVENT, listener);
  return () => window.removeEventListener(APP_MODE_CHANGED_EVENT, listener);
}
