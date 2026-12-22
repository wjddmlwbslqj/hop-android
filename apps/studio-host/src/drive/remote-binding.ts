import type { DriveWorkspaceMode, RemoteFileBinding } from './drive-types';

export type RemoteBindingListener = (
  workspace: DriveWorkspaceMode,
  binding: RemoteFileBinding | null,
) => void;

export interface RemoteWriteTarget {
  mountId: string;
  itemId: string | undefined;
  parentId: string;
  fileName: string;
  mimeType: string;
}

export function resolveWriteTarget(binding: RemoteFileBinding): RemoteWriteTarget {
  return {
    mountId: binding.mountId,
    // A Google Workspace native file cannot be overwritten directly via media upload:
    // the first save writes an editable OOXML file alongside it, then updates the new itemId.
    itemId: binding.exportedFromGoogle ? undefined : binding.itemId,
    parentId: binding.parentId || 'root',
    fileName: binding.fileName,
    mimeType: binding.mimeType,
  };
}

export class RemoteBindingStore {
  private readonly map = new Map<DriveWorkspaceMode, RemoteFileBinding>();
  private readonly listeners = new Set<RemoteBindingListener>();

  get(workspace: DriveWorkspaceMode): RemoteFileBinding | null {
    return this.map.get(workspace) ?? null;
  }

  set(workspace: DriveWorkspaceMode, binding: RemoteFileBinding): void {
    this.map.set(workspace, binding);
    this.notify(workspace, binding);
  }

  clear(workspace: DriveWorkspaceMode): void {
    if (!this.map.has(workspace)) return;
    this.map.delete(workspace);
    this.notify(workspace, null);
  }

  clearMount(mountId: string): void {
    for (const [workspace, binding] of [...this.map.entries()]) {
      if (binding.mountId === mountId) {
        this.map.delete(workspace);
        this.notify(workspace, null);
      }
    }
  }

  onChange(listener: RemoteBindingListener): () => void {
    this.listeners.add(listener);
    return () => {
      this.listeners.delete(listener);
    };
  }

  private notify(workspace: DriveWorkspaceMode, binding: RemoteFileBinding | null): void {
    for (const listener of this.listeners) {
      listener(workspace, binding);
    }
  }
}
