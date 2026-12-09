/**
 * Which workspaces has the user actually been in? The sheet host boots with a sample workbook, so "a sheet exists"
 * says nothing about "the user opened a sheet"; the slide workspace uses this to tell "no sheet open" from data.
 * Reads `app-mode` only; never writes the attribute.
 */
import { getAppMode, onAppModeChange, type AppMode, type AppModeChange } from './app-mode';

export interface WorkspaceVisits {
  /** the user was in that workspace at some point since the app started */
  has(mode: AppMode): boolean;
  dispose(): void;
}

export interface WorkspaceVisitSource {
  current(): AppMode;
  subscribe(callback: (change: AppModeChange) => void): () => void;
}

const APP_MODE_SOURCE: WorkspaceVisitSource = {
  current: () => getAppMode(),
  // no window in unit tests that mount the bridges headless
  subscribe: (callback) => (typeof window === 'undefined' ? () => undefined : onAppModeChange(callback)),
};

export function trackWorkspaceVisits(source: WorkspaceVisitSource = APP_MODE_SOURCE): WorkspaceVisits {
  const seen = new Set<AppMode>([source.current()]);
  const stop = source.subscribe((change) => { seen.add(change.mode); });
  return { has: (mode) => seen.has(mode), dispose: stop };
}
