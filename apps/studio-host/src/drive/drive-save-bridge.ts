import { t } from '../hop-i18n';
import type { DriveClient } from './drive-client';
import {
  ensureFormatExtension,
  mimeForExtension,
  type DriveWorkspaceMode,
  type RemoteFileBinding,
} from './drive-types';
import { RemoteBindingStore, resolveWriteTarget } from './remote-binding';

export interface WorkspaceSerializer {
  serializeDocument(format?: 'hwp' | 'hwpx' | 'docx'): Promise<{ bytes: Uint8Array; format: 'hwp' | 'hwpx' | 'docx' }>;
  markDocumentSaved(fileName: string, format: 'hwp' | 'hwpx' | 'docx'): void;
  serializeSheet(format: 'xlsx' | 'csv'): Promise<Uint8Array>;
  markSheetSaved(): void;
  serializePresentation(): Promise<Uint8Array>;
  markPresentationSaved(): void;
  notifyToast(message: string): void;
  setStatus(message: string): void;
}

export interface SaveToDriveFolderTarget {
  mountId: string;
  mountName: string;
  providerKind: RemoteFileBinding['providerKind'];
  parentId: string;
  fileName: string;
  format: string;
}

export class DriveSaveBridge {
  constructor(
    private readonly client: DriveClient,
    private readonly bindings: RemoteBindingStore,
    private readonly serializer: WorkspaceSerializer,
  ) {}

  async trySaveBound(mode: DriveWorkspaceMode): Promise<RemoteFileBinding | null> {
    const binding = this.bindings.get(mode);
    if (!binding) return null;

    const { bytes, finalExt } = await this.serializeForMode(mode, formatFromBinding(mode, binding.fileName));
    return this.writeBoundWithBytes(mode, binding, bytes, finalExt);
  }

  async saveBoundBytes(
    mode: DriveWorkspaceMode,
    bytes: Uint8Array,
    _fallbackName: string,
    ext: string,
  ): Promise<boolean> {
    const binding = this.bindings.get(mode);
    if (!binding) return false;
    if (mode === 'spreadsheet' && binding.fileName.toLowerCase().endsWith('.csv') && ext !== 'csv') {
      await this.trySaveBound('spreadsheet');
      return true;
    }
    await this.writeBoundWithBytes(mode, binding, bytes, ext);
    return true;
  }

  private async writeBoundWithBytes(
    mode: DriveWorkspaceMode,
    binding: RemoteFileBinding,
    bytes: Uint8Array,
    finalExt: string,
  ): Promise<RemoteFileBinding> {
    const target = resolveWriteTarget(binding);
    const fileName = binding.exportedFromGoogle
      ? ensureFormatExtension(target.fileName, finalExt)
      : target.fileName;
    const mimeType = mimeForExtension(finalExt);

    const saved = await this.client.writeFile({
      mountId: target.mountId,
      parentId: target.parentId,
      itemId: target.itemId,
      fileName,
      mimeType,
      bytes,
    });

    const nextBinding: RemoteFileBinding = {
      ...binding,
      itemId: saved.entry.id,
      parentId: saved.entry.parentId ?? target.parentId,
      fileName: saved.entry.name || fileName,
      mimeType,
      etag: saved.entry.etag ?? null,
      exportedFromGoogle: false,
    };
    this.bindings.set(mode, nextBinding);
    this.markClean(mode, nextBinding.fileName, finalExt);
    if (binding.exportedFromGoogle) {
      this.serializer.notifyToast(t('hop.drive.googleExportSaveCopy', { name: nextBinding.fileName }));
    } else {
      this.serializer.notifyToast(
        t('hop.drive.savedToMount', { name: nextBinding.fileName, mount: nextBinding.mountName }),
      );
    }
    this.serializer.setStatus(
      t('hop.drive.boundStatus', { mount: nextBinding.mountName, name: nextBinding.fileName }),
    );
    return nextBinding;
  }

  async saveToFolder(
    mode: DriveWorkspaceMode,
    target: SaveToDriveFolderTarget,
  ): Promise<RemoteFileBinding> {
    const { bytes, finalExt } = await this.serializeForMode(mode, target.format);
    const fileName = ensureFormatExtension(target.fileName, finalExt);
    const mimeType = mimeForExtension(finalExt);
    const saved = await this.client.writeFile({
      mountId: target.mountId,
      parentId: target.parentId,
      fileName,
      mimeType,
      bytes,
    });
    const nextBinding: RemoteFileBinding = {
      workspace: mode,
      mountId: target.mountId,
      mountName: target.mountName,
      providerKind: target.providerKind,
      itemId: saved.entry.id,
      parentId: saved.entry.parentId ?? target.parentId,
      fileName: saved.entry.name || fileName,
      mimeType,
      etag: saved.entry.etag ?? null,
      exportedFromGoogle: false,
    };
    this.bindings.set(mode, nextBinding);
    this.markClean(mode, nextBinding.fileName, finalExt);
    this.serializer.notifyToast(
      t('hop.drive.savedToMount', { name: nextBinding.fileName, mount: nextBinding.mountName }),
    );
    this.serializer.setStatus(
      t('hop.drive.boundStatus', { mount: nextBinding.mountName, name: nextBinding.fileName }),
    );
    return nextBinding;
  }

  private async serializeForMode(
    mode: DriveWorkspaceMode,
    requestedFormat: string,
  ): Promise<{ bytes: Uint8Array; finalExt: string }> {
    if (mode === 'document') {
      const fmt = requestedFormat === 'hwp' || requestedFormat === 'hwpx' || requestedFormat === 'docx'
        ? requestedFormat
        : undefined;
      const res = await this.serializer.serializeDocument(fmt);
      return { bytes: res.bytes, finalExt: res.format };
    }
    if (mode === 'spreadsheet') {
      const fmt = requestedFormat === 'csv' ? 'csv' : 'xlsx';
      return { bytes: await this.serializer.serializeSheet(fmt), finalExt: fmt };
    }
    return { bytes: await this.serializer.serializePresentation(), finalExt: 'pptx' };
  }

  private markClean(mode: DriveWorkspaceMode, fileName: string, ext: string): void {
    if (mode === 'document') {
      const fmt = ext === 'hwp' || ext === 'hwpx' ? ext : 'docx';
      this.serializer.markDocumentSaved(fileName, fmt);
    } else if (mode === 'spreadsheet') {
      this.serializer.markSheetSaved();
    } else {
      this.serializer.markPresentationSaved();
    }
  }
}

function formatFromBinding(mode: DriveWorkspaceMode, fileName: string): string {
  const lower = fileName.toLowerCase();
  if (mode === 'document') {
    if (lower.endsWith('.hwp')) return 'hwp';
    if (lower.endsWith('.hwpx')) return 'hwpx';
    return 'docx';
  }
  if (mode === 'spreadsheet') {
    return lower.endsWith('.csv') ? 'csv' : 'xlsx';
  }
  return 'pptx';
}
