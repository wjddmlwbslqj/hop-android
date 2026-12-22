import {
  isSupportedDriveEntry,
  type DriveEntry,
  type DriveMountSummary,
} from './drive-types';

export interface BreadcrumbItem {
  id: string;
  name: string;
}

export type DriveExplorerMode = 'browse' | 'save-as';

export interface DriveExplorerSnapshot {
  mode: DriveExplorerMode;
  mounts: DriveMountSummary[];
  selectedMountId: string | null;
  breadcrumbs: BreadcrumbItem[];
  searchQuery: string;
  onlySupported: boolean;
  entries: DriveEntry[];
  loading: boolean;
  error: string | null;
}

export function filterAndSortEntries(
  entries: readonly DriveEntry[],
  onlySupported: boolean,
  searchQuery: string,
): DriveEntry[] {
  const q = searchQuery.trim().toLowerCase();
  const filtered = entries.filter((entry) => {
    if (onlySupported && !isSupportedDriveEntry(entry)) return false;
    if (q && !entry.name.toLowerCase().includes(q)) return false;
    return true;
  });
  return [...filtered].sort((a, b) => {
    if (a.isFolder !== b.isFolder) return a.isFolder ? -1 : 1;
    return a.name.localeCompare(b.name);
  });
}

export function rootBreadcrumbForMount(mount: DriveMountSummary | undefined, fallbackName: string): BreadcrumbItem {
  const rootId = mount?.rootFolderId?.trim() || (mount?.kind === 'webdav' ? '/' : 'root');
  return {
    id: rootId,
    name: mount?.name || fallbackName,
  };
}

export class DriveExplorerState {
  private mode: DriveExplorerMode = 'browse';
  private mounts: DriveMountSummary[] = [];
  private selectedMountId: string | null = null;
  private breadcrumbs: BreadcrumbItem[] = [];
  private searchQuery = '';
  private onlySupported = true;
  private entries: DriveEntry[] = [];
  private loading = false;
  private error: string | null = null;

  resetForOpen(mode: DriveExplorerMode, preferredMountId?: string | null, rootLabel = 'Root'): void {
    this.mode = mode;
    this.searchQuery = '';
    this.onlySupported = mode === 'browse';
    this.error = null;
    if (preferredMountId && this.mounts.some((m) => m.id === preferredMountId)) {
      this.selectMount(preferredMountId, rootLabel);
    } else if (!this.selectedMountId || !this.mounts.some((m) => m.id === this.selectedMountId)) {
      this.selectMount(this.mounts[0]?.id ?? null, rootLabel);
    }
  }

  setMounts(mounts: DriveMountSummary[], rootLabel = 'Root'): void {
    this.mounts = mounts;
    if (!this.selectedMountId || !mounts.some((m) => m.id === this.selectedMountId)) {
      this.selectMount(mounts[0]?.id ?? null, rootLabel);
    }
  }

  selectMount(mountId: string | null, rootLabel = 'Root'): void {
    this.selectedMountId = mountId;
    const mount = this.mounts.find((m) => m.id === mountId);
    this.breadcrumbs = mount ? [rootBreadcrumbForMount(mount, rootLabel)] : [];
    this.entries = [];
    this.searchQuery = '';
    this.error = null;
  }

  enterFolder(entry: Pick<DriveEntry, 'id' | 'name'>): void {
    const existing = this.breadcrumbs.findIndex((b) => b.id === entry.id);
    if (existing >= 0) {
      this.breadcrumbs = this.breadcrumbs.slice(0, existing + 1);
    } else {
      this.breadcrumbs = [...this.breadcrumbs, { id: entry.id, name: entry.name }];
    }
    this.searchQuery = '';
  }

  navigateBreadcrumb(index: number): void {
    if (index < 0 || index >= this.breadcrumbs.length) return;
    this.breadcrumbs = this.breadcrumbs.slice(0, index + 1);
    this.searchQuery = '';
  }

  currentFolder(): BreadcrumbItem | null {
    return this.breadcrumbs[this.breadcrumbs.length - 1] ?? null;
  }

  setSearchQuery(query: string): void {
    this.searchQuery = query;
  }

  setOnlySupported(only: boolean): void {
    this.onlySupported = only;
  }

  setLoading(loading: boolean): void {
    this.loading = loading;
    if (loading) this.error = null;
  }

  setError(error: string | null): void {
    this.loading = false;
    this.error = error;
  }

  setEntries(entries: DriveEntry[]): void {
    this.loading = false;
    this.error = null;
    this.entries = entries;
  }

  visibleEntries(): DriveEntry[] {
    return filterAndSortEntries(this.entries, this.onlySupported, this.searchQuery);
  }

  snapshot(): DriveExplorerSnapshot {
    return {
      mode: this.mode,
      mounts: this.mounts,
      selectedMountId: this.selectedMountId,
      breadcrumbs: this.breadcrumbs,
      searchQuery: this.searchQuery,
      onlySupported: this.onlySupported,
      entries: this.visibleEntries(),
      loading: this.loading,
      error: this.error,
    };
  }
}
