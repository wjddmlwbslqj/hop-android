import { describe, expect, it } from 'vitest';
import {
  DriveExplorerState,
  filterAndSortEntries,
  rootBreadcrumbForMount,
} from './drive-explorer-state';
import type { DriveEntry, DriveMountSummary } from './drive-types';

function makeMount(overrides: Partial<DriveMountSummary> = {}): DriveMountSummary {
  return {
    id: 'm-1',
    kind: 'google-drive',
    name: 'My Google',
    connected: true,
    hasRefreshToken: true,
    createdAt: '2026-12-15T00:00:00Z',
    ...overrides,
  };
}

function makeEntry(overrides: Partial<DriveEntry> = {}): DriveEntry {
  return {
    id: 'e-1',
    name: 'notes.hwpx',
    path: '/notes.hwpx',
    isFolder: false,
    readOnly: false,
    ...overrides,
  };
}

describe('drive-explorer-state', () => {
  it('sorts folders first and filters supported entries and search query', () => {
    const entries = [
      makeEntry({ id: 'f1', name: 'zebra.docx' }),
      makeEntry({ id: 'd1', name: 'Beta', isFolder: true }),
      makeEntry({ id: 'f2', name: 'image.png' }),
      makeEntry({ id: 'd2', name: 'Alpha', isFolder: true }),
      makeEntry({ id: 'f3', name: 'apple.xlsx' }),
    ];

    const filtered = filterAndSortEntries(entries, true, '');
    expect(filtered.map((e) => e.name)).toEqual(['Alpha', 'Beta', 'apple.xlsx', 'zebra.docx']);

    const withAll = filterAndSortEntries(entries, false, 'a');
    expect(withAll.map((e) => e.name)).toEqual(['Alpha', 'Beta', 'apple.xlsx', 'image.png', 'zebra.docx']);
  });

  it('chooses appropriate root breadcrumb IDs by provider kind', () => {
    expect(rootBreadcrumbForMount(makeMount({ kind: 'webdav' }), 'Root').id).toBe('/');
    expect(rootBreadcrumbForMount(makeMount({ kind: 'onedrive' }), 'Root').id).toBe('root');
    expect(
      rootBreadcrumbForMount(makeMount({ kind: 'google-drive', rootFolderId: 'team-root' }), 'Root').id,
    ).toBe('team-root');
  });

  it('tracks mount selection, folder navigation, breadcrumbs, and loading/error state', () => {
    const state = new DriveExplorerState();
    const gdrive = makeMount({ id: 'g1', name: 'GDrive' });
    const webdav = makeMount({ id: 'w1', kind: 'webdav', name: 'NAS' });

    state.setMounts([gdrive, webdav]);
    state.resetForOpen('save-as', 'w1');

    let snap = state.snapshot();
    expect(snap.selectedMountId).toBe('w1');
    expect(snap.onlySupported).toBe(false);
    expect(snap.breadcrumbs).toEqual([{ id: '/', name: 'NAS' }]);

    state.enterFolder({ id: '/docs', name: 'docs' });
    state.enterFolder({ id: '/docs/2026', name: '2026' });
    expect(state.currentFolder()).toEqual({ id: '/docs/2026', name: '2026' });

    state.navigateBreadcrumb(1);
    expect(state.currentFolder()).toEqual({ id: '/docs', name: 'docs' });

    state.setLoading(true);
    expect(state.snapshot().loading).toBe(true);
    state.setError('Network timeout');
    snap = state.snapshot();
    expect(snap.loading).toBe(false);
    expect(snap.error).toBe('Network timeout');

    state.setEntries([makeEntry({ id: 'x1', name: 'plan.pptx' })]);
    snap = state.snapshot();
    expect(snap.error).toBeNull();
    expect(snap.entries).toHaveLength(1);
  });
});
