import { showToast } from '@/upstream/ui';
import { t } from '../hop-i18n';
import type { DriveClient } from './drive-client';
import { openDriveConnectDialog } from './drive-connect-dialog';
import { openDriveExplorerModal } from './drive-explorer-modal';
import { DriveSaveBridge, type WorkspaceSerializer } from './drive-save-bridge';
import {
  classifyDriveFile,
  type DriveEntry,
  type DriveMountSummary,
  type DriveWorkspaceMode,
  type RemoteFileBinding,
} from './drive-types';
import { RemoteBindingStore } from './remote-binding';

export interface DriveControllerHost {
  getAppMode(): DriveWorkspaceMode;
  hasOpenDocument(): boolean;
  getDefaultFileName(mode: DriveWorkspaceMode): string;
  getDefaultFormat(mode: DriveWorkspaceMode): string;
  openDocumentBytes(bytes: Uint8Array, fileName: string): Promise<boolean>;
  openSheetBytes(bytes: Uint8Array, fileName: string): Promise<boolean>;
  openSlideBytes(bytes: Uint8Array, fileName: string): Promise<boolean>;
  confirmDiscardSheet(): Promise<boolean>;
  confirmDiscardPresentation(): Promise<boolean>;
  onMountsChanged(): void;
  serializer: WorkspaceSerializer;
}

export class DriveController {
  readonly bindings = new RemoteBindingStore();
  readonly saveBridge: DriveSaveBridge;

  constructor(
    private readonly client: DriveClient,
    private readonly host: DriveControllerHost,
  ) {
    this.saveBridge = new DriveSaveBridge(client, this.bindings, host.serializer);
  }

  isAvailable(): boolean {
    return this.client.isAvailable();
  }

  async listMounts(): Promise<DriveMountSummary[]> {
    if (!this.client.isAvailable()) return [];
    try {
      return await this.client.listMounts();
    } catch {
      return [];
    }
  }

  clearBinding(mode: DriveWorkspaceMode): void {
    this.bindings.clear(mode);
  }

  async openExplorer(preferredMountId?: string | null): Promise<boolean> {
    return openDriveExplorerModal(this.client, {
      mode: 'browse',
      preferredMountId,
      onOpenFile: (mount, entry) => this.openRemoteEntry(mount, entry),
      onMountsChanged: () => this.host.onMountsChanged(),
    });
  }

  async openSaveToDrive(): Promise<boolean> {
    const mode = this.host.getAppMode();
    if (mode === 'document' && !this.host.hasOpenDocument()) {
      return false;
    }
    const existing = this.bindings.get(mode);
    return openDriveExplorerModal(this.client, {
      mode: 'save-as',
      workspace: mode,
      preferredMountId: existing?.mountId ?? null,
      defaultFileName: existing?.fileName ?? this.host.getDefaultFileName(mode),
      defaultFormat: this.host.getDefaultFormat(mode),
      onSaveHere: async ({ mount, parentId, fileName, format }) => {
        await this.saveBridge.saveToFolder(mode, {
          mountId: mount.id,
          mountName: mount.name,
          providerKind: mount.kind,
          parentId,
          fileName,
          format,
        });
      },
      onMountsChanged: () => this.host.onMountsChanged(),
    });
  }

  async openConnectDialog(): Promise<DriveMountSummary | null> {
    const mount = await openDriveConnectDialog(this.client);
    if (mount) {
      showToast({ message: t('hop.drive.oauthSuccess', { name: mount.name }) });
      this.host.onMountsChanged();
    }
    return mount;
  }

  async trySaveBound(mode: DriveWorkspaceMode): Promise<RemoteFileBinding | null> {
    return this.saveBridge.trySaveBound(mode);
  }

  async saveBoundBytes(
    mode: DriveWorkspaceMode,
    bytes: Uint8Array,
    fileName: string,
    ext: string,
  ): Promise<boolean> {
    return this.saveBridge.saveBoundBytes(mode, bytes, fileName, ext);
  }

  private async openRemoteEntry(mount: DriveMountSummary, entry: DriveEntry): Promise<boolean> {
    const targetKind = classifyDriveFile(entry);
    if (targetKind === 'unsupported' || targetKind === 'folder') {
      showToast({ message: t('hop.drive.unsupportedOpen', { name: entry.name }) });
      return false;
    }
    if (targetKind === 'spreadsheet' && !(await this.host.confirmDiscardSheet())) return false;
    if (targetKind === 'presentation' && !(await this.host.confirmDiscardPresentation())) return false;

    try {
      const { result, bytes } = await this.client.readFile(mount.id, entry.id);
      let opened = false;
      if (targetKind === 'document') {
        opened = await this.host.openDocumentBytes(bytes, result.fileName);
      } else if (targetKind === 'spreadsheet') {
        opened = await this.host.openSheetBytes(bytes, result.fileName);
      } else {
        opened = await this.host.openSlideBytes(bytes, result.fileName);
      }
      if (!opened) return false;

      const binding: RemoteFileBinding = {
        workspace: targetKind,
        mountId: mount.id,
        mountName: mount.name,
        providerKind: mount.kind,
        itemId: result.entry.id,
        parentId: result.entry.parentId ?? mount.rootFolderId ?? 'root',
        fileName: result.fileName,
        mimeType: result.mimeType,
        etag: result.entry.etag ?? null,
        exportedFromGoogle: result.exportedFromGoogle,
      };
      this.bindings.set(targetKind, binding);
      showToast({
        message: t('hop.drive.openedFromDrive', { name: binding.fileName, mount: mount.name }),
      });
      this.host.serializer.setStatus(
        t('hop.drive.boundStatus', { mount: mount.name, name: binding.fileName }),
      );
      return true;
    } catch (err) {
      const msg = t('hop.drive.openFailed', { error: err instanceof Error ? err.message : String(err) });
      this.host.serializer.setStatus(msg);
      showToast({ message: msg });
      return false;
    }
  }
}
