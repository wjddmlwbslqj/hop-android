import { describe, expect, it, vi } from 'vitest';
import type { AppMode, AppModeChange } from './app-mode';
import { trackWorkspaceVisits, type WorkspaceVisitSource } from './workspace-visits';

function source(initial: AppMode) {
  let listener: ((change: AppModeChange) => void) | null = null;
  const stop = vi.fn(() => { listener = null; });
  const src: WorkspaceVisitSource = {
    current: () => initial,
    subscribe: (cb) => { listener = cb; return stop; },
  };
  return { src, stop, emit: (mode: AppMode) => listener?.({ mode, previous: initial } as AppModeChange) };
}

describe('trackWorkspaceVisits', () => {
  it('starts with the workspace the app is in', () => {
    const { src } = source('document');
    const visits = trackWorkspaceVisits(src);
    expect(visits.has('document')).toBe(true);
    expect(visits.has('spreadsheet')).toBe(false);
  });

  it('remembers every workspace the user switched to, even after leaving it', () => {
    const { src, emit } = source('document');
    const visits = trackWorkspaceVisits(src);
    emit('spreadsheet');
    emit('presentation');
    emit('document');
    expect(visits.has('spreadsheet')).toBe(true);
    expect(visits.has('presentation')).toBe(true);
  });

  it('stops listening on dispose and keeps what it has seen', () => {
    const { src, stop, emit } = source('document');
    const visits = trackWorkspaceVisits(src);
    emit('spreadsheet');
    visits.dispose();
    expect(stop).toHaveBeenCalledTimes(1);
    emit('presentation');
    expect(visits.has('spreadsheet')).toBe(true);
    expect(visits.has('presentation')).toBe(false);
  });

  it('works without a window (headless unit tests): the default source never throws', () => {
    const visits = trackWorkspaceVisits();
    expect(typeof visits.has('document')).toBe('boolean');
    expect(() => visits.dispose()).not.toThrow();
  });
});
