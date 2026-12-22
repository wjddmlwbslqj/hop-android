import { WasmBridge } from '@/upstream/core';
import type { DocumentInfo } from '@/upstream/core';
import { readFile, remove, stat, writeFile } from '@tauri-apps/plugin-fs';
import { getCurrentWindow } from '@tauri-apps/api/window';
import { finiteFileSize, readFileInChunks, writeFileInChunks } from './chunked-fs';
import {
  cacheContentUriSyncOnAndroid,
  cacheRecentDocumentAsyncOnAndroid,
  pickDocumentOnAndroid,
  printWebViewOnAndroid,
  resolveAndroidDisplayName,
} from './android-bridge';
import { detectDocumentFormatFromName, isLegacyWordDocName, type DocumentFormat } from './document-files';
import {
  createBlankDocxDocument,
  exportWasmToDocx,
  isDocxBytes,
  type DocxExportWasm,
  type DocxWasmTarget,
} from './docx';
import { loadDocumentForOpen } from './document-open';
import { isDocBytes } from './doc';
import { showConversionNotices } from '../ui/conversion-notices';
import type { PrintOrientation } from '../ui/print-job';
import { isSpreadsheetFileName, isXlsxZipBytes } from '../spreadsheet/io/spreadsheet-files';
import { isXlsOle2Bytes } from '../spreadsheet/io/xls-legacy-read';
import {
  isLegacyPptOleBytes,
  isPptxZipBytes,
  isPresentationFileName,
} from '../presentation/io/presentation-files';
import { detectDesktopPlatform } from './platform';
import { beginLoadingOverlay, yieldToNextPaint } from '../ui/loading-overlay';
import { t } from '../hop-i18n';

interface NativeOpenResult {
  docId: string;
  fileName: string;
  sourcePath?: string | null;
  format: DocumentFormat;
  pageCount: number;
  revision: number;
  dirty: boolean;
  warnings: unknown[];
}

interface SourceFingerprint {
  len: number;
  modifiedMillis: number;
  contentHash: number;
}

interface ExternalModificationStatus {
  changed: boolean;
  sourcePath?: string | null;
  reason?: string | null;
}

export type DesktopUpdateState =
  | { status: 'idle' }
  | {
      status: 'available';
      version: string;
    }
  | {
      status: 'downloading';
      version: string;
      downloadedBytes: number;
      totalBytes?: number | null;
    }
  | {
      status: 'ready';
      version: string;
    }
  | {
      status: 'error';
      version: string;
      message: string;
    };

export interface DesktopSaveResult {
  docId: string;
  sourcePath?: string | null;
  format: DocumentFormat;
  revision: number;
  dirty: boolean;
  warnings: unknown[];
}

export interface RecentDocument {
  path: string;
  fileName: string;
  cachePath?: string | null;
}

export interface OpenDocumentOptions {
  fileName?: string;
  cachePath?: string | null;
}

export interface DesktopLoadPayload {
  docInfo: DocumentInfo;
  message: string;
  sourceBytes?: Uint8Array;
}

export interface ActiveDocumentMeta {
  docId: string | null;
  sourcePath: string | null;
  format: DocumentFormat;
  fileName: string;
}

export interface DesktopBridgeApi {
  openDocumentFromDialog(): Promise<DesktopLoadPayload | null>;
  openDocumentByPath(path: string, options?: OpenDocumentOptions): Promise<DesktopLoadPayload | null>;
  takePendingOpenPaths(): Promise<string[]>;
  createNewDocumentAsync(): Promise<DesktopLoadPayload | null>;
  createNewDocxDocumentAsync(): Promise<DesktopLoadPayload | null>;
  createNewWindow(): Promise<string>;
  saveDocumentFromCommand(): Promise<DesktopSaveResult | null>;
  saveDocumentAsFromCommand(): Promise<DesktopSaveResult | null>;
  saveDocumentAsFormatFromCommand(format: 'hwp' | 'hwpx' | 'docx'): Promise<DesktopSaveResult | null>;
  exportPdfFromCommand(): Promise<string | null>;
  /** `jobName` names the Android print job (sheets pass their workbook title); defaults to the open document. */
  printCurrentWebview(jobName?: string, orientation?: PrintOrientation): Promise<void>;
  destroyCurrentWindow(): Promise<void>;
  cancelAppQuit(): Promise<void>;
  revealInFolder(): Promise<void>;
  listRecentDocuments(): Promise<RecentDocument[]>;
  clearRecentDocuments(): Promise<void>;
  renderDocumentPreview(path: string): Promise<string>;
  getUpdateState(): Promise<DesktopUpdateState>;
  startUpdateInstall(): Promise<void>;
  restartToApplyUpdate(): Promise<void>;
  hasUnsavedChanges(): boolean;
  markDocumentDirty(): void;
  confirmWindowClose(): Promise<boolean>;
  getActiveDocumentMeta(): ActiveDocumentMeta;
  syncActiveTabDocument(meta: ActiveDocumentMeta & { dirty: boolean }): void;
  clearActiveTabDocument(): void;
  openDocumentFromBytes(bytes: Uint8Array, fileName: string): Promise<DesktopLoadPayload | null>;
  serializeCurrentDocument(preferredFormat?: 'hwp' | 'hwpx' | 'docx'): Promise<{
    bytes: Uint8Array;
    format: 'hwp' | 'hwpx' | 'docx';
  }>;
  markDocumentSavedExternally(fileName: string, format: DocumentFormat): DesktopSaveResult;
}

export class TauriBridge extends WasmBridge implements DesktopBridgeApi {
  private docId: string | null = null;
  private sourcePath: string | null = null;
  private sourceFormat: DocumentFormat = 'hwp';
  private revision = 0;
  private dirty = false;
  private documentOperationPending = false;

  async openDocumentFromDialog(): Promise<DesktopLoadPayload | null> {
    return this.withDocumentOperation(async () => {
      const isAndroid = detectDesktopPlatform() === 'android';
      if (isAndroid && this.docId) {
        this.dirty = false;
      }
      if (isAndroid) {
        const picked = await pickDocumentOnAndroid();
        if (picked.status === 'cancelled') return null;
        if (picked.status === 'picked') {
          return this.openDocumentPath(picked.intent.uri, {
            fileName: picked.intent.fileName,
          });
        }
      }
      const { open } = await import('@tauri-apps/plugin-dialog');
      const selected = await open(
        isAndroid
          ? { multiple: false }
          : {
              multiple: false,
              filters: [{ name: t('hop.save.filterAllSupported'), extensions: ['hwp', 'hwpx', 'docx', 'doc', 'xlsx', 'xls', 'csv', 'tsv', 'pptx', 'ppt'] }],
            },
      );
      if (!selected || Array.isArray(selected)) return null;
      return this.openDocumentPath(selected);
    });
  }

  async openDocumentByPath(
    path: string,
    options?: OpenDocumentOptions,
  ): Promise<DesktopLoadPayload | null> {
    return this.withDocumentOperation(() => {
      if (this.isAndroidPlatform() && this.docId) {
        this.dirty = false;
      }
      return this.openDocumentPath(path, options);
    });
  }

  private async openDocumentPath(
    path: string,
    options?: OpenDocumentOptions,
  ): Promise<DesktopLoadPayload | null> {
    if (!(await this.confirmReadyForDocumentReplacement())) return null;

    const releaseOverlay = beginLoadingOverlay(t('hop.status.loadingFile'));
    await yieldToNextPaint();
    try {
      const normalizedPath = this.normalizeDocumentPath(path);
      if (this.isContentUri(normalizedPath)) {
        return await this.openContentUri(normalizedPath, options);
      }
      if (isSpreadsheetFileName(normalizedPath)) {
        const { bytes } = await this.readFileForOpen(normalizedPath);
        const fileName = options?.fileName?.trim() || this.extractFileNameFromUri(normalizedPath);
        window.dispatchEvent(new CustomEvent('hop-open-spreadsheet-bytes', { detail: { bytes, fileName } }));
        return null;
      }
      if (isLegacyWordDocName(normalizedPath)) {
        const { bytes } = await this.readFileForOpen(normalizedPath);
        return await this.openLegacyWordDoc(bytes, this.extractFileNameFromUri(normalizedPath));
      }
      if (isPresentationFileName(normalizedPath)) {
        const { bytes } = await this.readFileForOpen(normalizedPath);
        const fileName = options?.fileName?.trim() || this.extractFileNameFromUri(normalizedPath);
        window.dispatchEvent(new CustomEvent('hop-open-presentation-bytes', { detail: { bytes, fileName } }));
        return null;
      }

      await this.invoke<void>('prepare_document_open', { path: normalizedPath });
      const { bytes, sourceFingerprint } = await this.readFileForOpen(normalizedPath);
      const result = await this.invoke<NativeOpenResult>('open_document_tracking', {
        path: normalizedPath,
        sourceFingerprint,
      });
      const previousDocId = this.docId;
      try {
        const info = await loadDocumentForOpen(this, bytes, result.fileName);
        if (!info) {
          await this.closeNativeDocument(result.docId);
          return null;
        }
        const openedFormat: DocumentFormat =
          result.format === 'docx' || (await isDocxBytes(bytes))
            ? 'docx'
            : this.normalizedSourceFormat(super.getSourceFormat());
        this.applyNativeOpenResult(result, openedFormat);
        await this.noteFinderRecentDocument(normalizedPath);
        await this.recordRecentDocument(normalizedPath);
        await this.closeReplacedDocument(previousDocId, result.docId);
        return {
          docInfo: info,
          message: t('ui.sbMessage.filePages', { p1: result.fileName, p2: info.pageCount }),
          sourceBytes: bytes,
        };
      } catch (error) {
        await this.closeNativeDocument(result.docId);
        throw error;
      }
    } finally {
      releaseOverlay();
    }
  }

  async takePendingOpenPaths(): Promise<string[]> {
    return this.invoke<string[]>('take_pending_open_paths');
  }

  async createNewDocumentAsync(): Promise<DesktopLoadPayload | null> {
    return this.withDocumentOperation(() => this.createDocument());
  }

  private async createDocument(): Promise<DesktopLoadPayload | null> {
    if (!(await this.confirmReadyForDocumentReplacement())) return null;

    const result = await this.invoke<NativeOpenResult>('create_document');
    const previousDocId = this.docId;
    try {
      const info = super.createNewDocument();
      this.applyNativeOpenResult(result);
      await this.closeReplacedDocument(previousDocId, result.docId);
      return {
        docInfo: info,
        message: t('ui.sbMessage.filePages', { p1: result.fileName, p2: info.pageCount }),
      };
    } catch (error) {
      await this.closeNativeDocument(result.docId);
      throw error;
    }
  }

  async createNewDocxDocumentAsync(): Promise<DesktopLoadPayload | null> {
    return this.withDocumentOperation(() => this.createDocxDocument());
  }

  // A .doc is converted to DOCX on open. It gets a native session with no source path so a plain save
  // asks for a .docx path instead of writing DOCX bytes over the original .doc file.
  private async openLegacyWordDoc(bytes: Uint8Array, fileName: string): Promise<DesktopLoadPayload | null> {
    const result = await this.invoke<NativeOpenResult>('create_document');
    const previousDocId = this.docId;
    try {
      const info = await loadDocumentForOpen(this, bytes, fileName, showConversionNotices);
      if (!info) {
        await this.closeNativeDocument(result.docId);
        return null;
      }
      // Keep the .doc name so file:convert-format offers DOCX; a plain save still asks for a .docx path.
      this.applyNativeOpenResult({ ...result, fileName, format: 'docx' }, 'docx');
      await this.closeReplacedDocument(previousDocId, result.docId);
      return { docInfo: info, message: t('ui.sbMessage.filePages', { p1: fileName, p2: info.pageCount }) };
    } catch (error) {
      await this.closeNativeDocument(result.docId);
      throw error;
    }
  }

  private async createDocxDocument(): Promise<DesktopLoadPayload | null> {
    if (!(await this.confirmReadyForDocumentReplacement())) return null;

    const result = await this.invoke<NativeOpenResult>('create_document');
    const previousDocId = this.docId;
    try {
      const docxTitle = t('hop.window.untitledDocx');
      const info = createBlankDocxDocument(this as unknown as DocxWasmTarget, docxTitle);
      this.applyNativeOpenResult({ ...result, fileName: docxTitle, format: 'docx' }, 'docx');
      await this.closeReplacedDocument(previousDocId, result.docId);
      return {
        docInfo: info,
        message: t('ui.sbMessage.filePages', { p1: docxTitle, p2: info.pageCount }),
      };
    } catch (error) {
      await this.closeNativeDocument(result.docId);
      throw error;
    }
  }

  async createNewWindow(): Promise<string> {
    return this.invoke<string>('create_editor_window');
  }

  getSourceFormat(): string {
    return this.sourceFormat;
  }

  async saveDocumentFromCommand(): Promise<DesktopSaveResult | null> {
    return this.withDocumentOperation(() => this.saveDocument());
  }

  private async saveDocument(): Promise<DesktopSaveResult | null> {
    const docId = this.ensureDocumentLoaded();
    if (this.requiresPasswordForSave) {
      throw new Error(t('hop.save.encryptedInPlace'));
    }
    if (this.sourceFormat === 'docx') {
      if (!this.sourcePath) {
        return this.saveDocumentAs('docx');
      }
      if (this.isContentUri(this.sourcePath) || this.isAndroidContentDoc(docId)) {
        try {
          return await this.saveDocxToContentUri(docId, this.sourcePath);
        } catch (error) {
          console.warn('[TauriBridge] Direct content:// DOCX overwrite failed, falling back to Save As:', error);
          return this.saveDocumentAs('docx');
        }
      }
      return this.saveDocxThroughStaging(docId, null);
    }
    if (this.sourceFormat === 'hwpx') {
      if (!this.sourcePath) {
        return this.saveDocumentAs('hwpx');
      }
      if (this.isContentUri(this.sourcePath) || this.isAndroidContentDoc(docId)) {
        try {
          return await this.saveHwpxToContentUri(docId, this.sourcePath);
        } catch (error) {
          console.warn('[TauriBridge] Direct content:// HWPX overwrite failed, falling back to Save As:', error);
          return this.saveDocumentAs('hwpx');
        }
      }
      return this.saveHwpxThroughStaging(docId, null);
    }
    if (!this.sourcePath) {
      return this.saveDocumentAs('hwp');
    }
    if (this.isContentUri(this.sourcePath) || this.isAndroidContentDoc(docId)) {
      try {
        return await this.saveHwpToContentUri(docId, this.sourcePath);
      } catch (error) {
        console.warn('[TauriBridge] Direct content:// overwrite failed, falling back to Save As:', error);
        return this.saveDocumentAs('hwp');
      }
    }
    return this.saveHwpThroughStaging(docId, null);
  }

  async saveDocumentAsFromCommand(): Promise<DesktopSaveResult | null> {
    return this.withDocumentOperation(() => this.saveDocumentAs());
  }

  async saveDocumentAsFormatFromCommand(format: 'hwp' | 'hwpx' | 'docx'): Promise<DesktopSaveResult | null> {
    return this.withDocumentOperation(() => this.saveDocumentAs(format));
  }

  private async saveDocumentAs(preferredFormat?: 'hwp' | 'hwpx' | 'docx'): Promise<DesktopSaveResult | null> {
    const docId = this.ensureDocumentLoaded();
    const targetFormat =
      preferredFormat ??
      (this.sourceFormat === 'docx' ? 'docx' : this.sourceFormat === 'hwpx' ? 'hwpx' : 'hwp');
    if (targetFormat === 'docx') {
      const targetPath = await this.selectSavePath(
        this.suggestedDocxName(),
        t('hop.save.filterDocx'),
        ['docx'],
      );
      if (!targetPath) return null;
      if (this.requiresPasswordForSave) {
        const { message } = await import('@tauri-apps/plugin-dialog');
        const saveWithoutPassword = t('dialog.saveAs.plaintextButton.text');
        const choice = await message(t('hop.save.withoutPasswordPrompt'), {
          title: saveWithoutPassword, kind: 'warning',
          buttons: { ok: saveWithoutPassword, cancel: t('hop.common.cancel') },
        });
        if (choice !== saveWithoutPassword && choice !== 'Ok') return null;
      }
      if (this.isContentUri(targetPath) || this.isAndroidContentDoc(docId)) {
        return this.saveDocxToContentUri(docId, targetPath);
      }
      return this.saveDocxThroughStaging(docId, this.withExtension(targetPath, 'docx'));
    }

    if (targetFormat === 'hwpx') {
      const targetPath = await this.selectSavePath(
        this.suggestedHwpxName(),
        t('hop.save.filterHwpx'),
        ['hwpx'],
      );
      if (!targetPath) return null;
      if (this.requiresPasswordForSave) {
        const { message } = await import('@tauri-apps/plugin-dialog');
        const saveWithoutPassword = t('dialog.saveAs.plaintextButton.text');
        const choice = await message(t('hop.save.withoutPasswordPrompt'), {
          title: saveWithoutPassword, kind: 'warning',
          buttons: { ok: saveWithoutPassword, cancel: t('hop.common.cancel') },
        });
        if (choice !== saveWithoutPassword && choice !== 'Ok') return null;
      }
      if (this.isContentUri(targetPath) || this.isAndroidContentDoc(docId)) {
        return this.saveHwpxToContentUri(docId, targetPath);
      }
      return this.saveHwpxThroughStaging(docId, this.withExtension(targetPath, 'hwpx'));
    }

    const targetPath = await this.selectSavePath(this.suggestedHwpName(), t('hop.save.filterHwp'), ['hwp']);
    if (!targetPath) return null;
    if (this.requiresPasswordForSave) {
      const { message } = await import('@tauri-apps/plugin-dialog');
      const saveWithoutPassword = t('dialog.saveAs.plaintextButton.text');
      const choice = await message(t('hop.save.withoutPasswordPrompt'), {
        title: saveWithoutPassword, kind: 'warning',
        buttons: { ok: saveWithoutPassword, cancel: t('hop.common.cancel') },
      });
      if (choice !== saveWithoutPassword && choice !== 'Ok') return null;
    }
    if (this.isContentUri(targetPath) || this.isAndroidContentDoc(docId)) {
      return this.saveHwpToContentUri(docId, targetPath);
    }
    return this.saveHwpThroughStaging(docId, this.withExtension(targetPath, 'hwp'));
  }

  async exportPdfFromCommand(): Promise<string | null> {
    return this.withDocumentOperation(() => this.exportPdf());
  }

  private async exportPdf(): Promise<string | null> {
    this.ensureDocumentLoaded();
    if (this.isAndroidPlatform()) {
      if (!printWebViewOnAndroid(this.fileName || t('hop.window.untitled'))) {
        window.print();
      }
      return null;
    }
    const targetPath = await this.selectSavePath(this.suggestedPdfName(), t('hop.save.filterPdf'), ['pdf']);
    if (!targetPath) return null;
    const finalPath = this.withExtension(targetPath, 'pdf');
    const stagedPath = await this.invoke<string>('prepare_staged_hwp_pdf_export', {
      targetPath: finalPath,
    });
    try {
      await this.writeCurrentHwpToPath(stagedPath);
      return await this.invoke<string>('export_pdf_from_hwp_path', {
        stagedPath,
        targetPath: finalPath,
        pageRange: null,
        openAfter: true,
      });
    } finally {
      await remove(stagedPath).catch(() => undefined);
    }
  }

  async printCurrentWebview(jobName?: string, orientation?: PrintOrientation): Promise<void> {
    if (this.isAndroidPlatform()) {
      if (!printWebViewOnAndroid(jobName || this.fileName || t('hop.window.untitled'), orientation?.landscape ?? false)) {
        window.print();
      }
      return;
    }
    await this.withDocumentOperation(() => this.invoke<void>('print_webview'));
  }

  async destroyCurrentWindow(): Promise<void> {
    if (this.isAndroidPlatform()) return;
    await this.invoke<void>('destroy_current_window');
  }

  async cancelAppQuit(): Promise<void> {
    if (this.isAndroidPlatform()) return;
    await this.invoke<void>('cancel_app_quit');
  }

  async revealInFolder(): Promise<void> {
    if (!this.sourcePath || this.isAndroidPlatform() || this.isContentUri(this.sourcePath)) return;
    await this.invoke<void>('reveal_in_folder', { path: this.sourcePath });
  }

  async listRecentDocuments(): Promise<RecentDocument[]> {
    return this.invoke<RecentDocument[]>('list_recent_documents');
  }

  async clearRecentDocuments(): Promise<void> {
    await this.invoke<void>('clear_recent_documents');
  }

  async renderDocumentPreview(path: string): Promise<string> {
    if (this.isAndroidPlatform() || this.isContentUri(path)) return '';
    if (detectDocumentFormatFromName(path) === 'docx') return '';
    return this.invoke<string>('render_document_preview', { path });
  }

  async getUpdateState(): Promise<DesktopUpdateState> {
    return this.invoke<DesktopUpdateState>('get_update_state');
  }

  async startUpdateInstall(): Promise<void> {
    await this.invoke<void>('start_update_install');
  }

  async restartToApplyUpdate(): Promise<void> {
    await this.invoke<void>('restart_to_apply_update');
  }

  hasUnsavedChanges(): boolean {
    return Boolean(this.docId && this.dirty);
  }

  markDocumentDirty(): void {
    if (!this.docId || this.dirty) return;
    this.dirty = true;
    if (!this.isVirtualDoc(this.docId)) {
      void this.invoke<void>('mark_document_dirty', { docId: this.docId }).catch((error: unknown) => {
        console.warn('[TauriBridge] native dirty state update failed:', error);
      });
    }
    this.updateDocumentTitle();
  }

  async confirmWindowClose(): Promise<boolean> {
    if (this.documentOperationPending) return false;
    return this.withDocumentOperation(async () => {
      const canClose = await this.confirmReadyForDocumentReplacement();
      if (canClose) await this.releaseCurrentNativeDocument();
      return canClose;
    });
  }

  getActiveDocumentMeta(): ActiveDocumentMeta {
    return {
      docId: this.docId,
      sourcePath: this.sourcePath,
      format: this.sourceFormat,
      fileName: this.fileName,
    };
  }

  syncActiveTabDocument(meta: ActiveDocumentMeta & { dirty: boolean }): void {
    this.docId = meta.docId;
    this.sourcePath = meta.sourcePath;
    this.sourceFormat = meta.format;
    this.fileName = meta.fileName;
    this.dirty = meta.dirty;
    this.updateDocumentTitle();
  }

  clearActiveTabDocument(): void {
    this.docId = null;
    this.sourcePath = null;
    this.sourceFormat = 'hwp';
    this.fileName = '';
    this.dirty = false;
    this.updateDocumentTitle();
  }

  async openDocumentFromBytes(
    bytes: Uint8Array,
    fileName: string,
  ): Promise<DesktopLoadPayload | null> {
    return this.withDocumentOperation(async () => {
      if (!(await this.confirmReadyForDocumentReplacement())) return null;
      const previousDocId = this.docId;
      const legacyDoc = isDocBytes(bytes);
      const info = await loadDocumentForOpen(this, bytes, fileName, showConversionNotices);
      if (!info) return null;
      this.docId = `remote-${Date.now()}`;
      this.sourcePath = null;
      this.sourceFormat =
        (await isDocxBytes(bytes)) || detectDocumentFormatFromName(fileName) === 'docx'
          ? 'docx'
          : this.normalizedSourceFormat(super.getSourceFormat());
      if (legacyDoc) this.sourceFormat = 'docx';
      this.revision = 0;
      this.dirty = false;
      this.requiresPasswordForSave = false;
      this.fileName = fileName;
      this.updateDocumentTitle();
      if (previousDocId && !this.isVirtualDoc(previousDocId)) {
        await this.closeNativeDocument(previousDocId);
      }
      return {
        docInfo: info,
        message: t('ui.sbMessage.filePages', { p1: fileName, p2: info.pageCount }),
        sourceBytes: bytes,
      };
    });
  }

  async serializeCurrentDocument(preferredFormat?: 'hwp' | 'hwpx' | 'docx'): Promise<{
    bytes: Uint8Array;
    format: 'hwp' | 'hwpx' | 'docx';
  }> {
    this.ensureDocumentLoaded();
    const targetFormat: 'hwp' | 'hwpx' | 'docx' =
      preferredFormat ??
      (this.sourceFormat === 'docx' ? 'docx' : this.sourceFormat === 'hwpx' ? 'hwpx' : 'hwp');
    if (targetFormat === 'docx') {
      return {
        bytes: await exportWasmToDocx(this as unknown as DocxExportWasm),
        format: 'docx',
      };
    }
    if (targetFormat === 'hwpx') {
      return {
        bytes: this.exportHwpxBytes(),
        format: 'hwpx',
      };
    }
    return {
      bytes: super.exportHwp(),
      format: 'hwp',
    };
  }

  markDocumentSavedExternally(fileName: string, format: DocumentFormat): DesktopSaveResult {
    const docId = this.ensureDocumentLoaded();
    this.sourceFormat = format;
    this.fileName = fileName;
    this.revision += 1;
    this.dirty = false;
    this.requiresPasswordForSave = false;
    this.updateDocumentTitle();
    return {
      docId,
      sourcePath: this.sourcePath,
      format,
      revision: this.revision,
      dirty: false,
      warnings: [],
    };
  }

  // A password or native dialog can stay open while Finder/menu events arrive.
  // Keep each document transaction exclusive; internal safety saves share its lock.
  private async withDocumentOperation<T>(operation: () => Promise<T>): Promise<T> {
    if (this.documentOperationPending) {
      if (this.isAndroidPlatform()) {
        this.documentOperationPending = false;
      } else {
        throw new Error(t('hop.save.busy'));
      }
    }
    this.documentOperationPending = true;
    try {
      return await operation();
    } finally {
      this.documentOperationPending = false;
    }
  }

  private async invoke<T>(command: string, args: Record<string, unknown> = {}): Promise<T> {
    const { invoke } = await import('@tauri-apps/api/core');
    return invoke<T>(command, args);
  }

  private async closeNativeDocument(docId: string): Promise<void> {
    if (this.isVirtualDoc(docId)) return;
    try {
      await this.invoke<void>('close_document', { docId });
    } catch (error) {
      console.warn('[TauriBridge] native document cleanup failed:', error);
    }
  }

  private async recordRecentDocument(
    path: string,
    fileName?: string,
    cachePath?: string | null,
  ): Promise<void> {
    const args: Record<string, unknown> = { path };
    if (fileName) args.fileName = fileName;
    if (cachePath) args.cachePath = cachePath;
    await this.invoke<void>('record_recent_document', args).catch((error: unknown) => {
      console.warn('[TauriBridge] recent document update failed:', error);
    });
  }

  private async noteFinderRecentDocument(path: string): Promise<void> {
    await this.invoke<void>('note_finder_recent_document', { path }).catch((error: unknown) => {
      console.warn('[TauriBridge] Finder recent document update failed:', error);
    });
  }

  private async closeReplacedDocument(previousDocId: string | null, nextDocId: string): Promise<void> {
    if (previousDocId && previousDocId !== nextDocId) {
      await this.closeNativeDocument(previousDocId);
    }
  }

  private async releaseCurrentNativeDocument(): Promise<void> {
    if (this.docId) {
      await this.closeNativeDocument(this.docId);
    }
    this.docId = null;
    this.sourcePath = null;
    this.dirty = false;
    this.updateDocumentTitle();
  }

  private ensureDocumentLoaded(): string {
    if (!this.docId) throw new Error(t('hop.save.noDocument'));
    return this.docId;
  }

  private async selectSavePath(
    defaultPath: string,
    filterName: string,
    extensions: string[],
  ): Promise<string | null> {
    const { save } = await import('@tauri-apps/plugin-dialog');
    if (detectDesktopPlatform() === 'android') {
      return save({ defaultPath });
    }
    return save({
      defaultPath,
      filters: [{ name: filterName, extensions }],
    });
  }

  private async saveHwpThroughStaging(
    docId: string,
    targetPath: string | null,
  ): Promise<DesktopSaveResult | null> {
    const finalPath = targetPath ?? this.sourcePath;
    if (!finalPath) throw new Error(t('hop.save.needsPath'));

    const allowExternalOverwrite = await this.confirmExternalOverwriteIfNeeded(docId, finalPath);
    if (allowExternalOverwrite === null) return null;

    const stagedPath = await this.invoke<string>('prepare_staged_hwp_save', { targetPath: finalPath });
    try {
      await this.writeCurrentHwpToPath(stagedPath);
      const result = await this.invoke<DesktopSaveResult>('commit_staged_hwp_save', {
        docId,
        stagedPath,
        targetPath: finalPath,
        expectedRevision: this.revision,
        allowExternalOverwrite,
      });
      this.applyNativeSaveResult(result);
      this.requiresPasswordForSave = false;
      await this.noteFinderRecentDocument(finalPath);
      return result;
    } finally {
      await remove(stagedPath).catch(() => undefined);
    }
  }

  private async saveHwpxThroughStaging(
    docId: string,
    targetPath: string | null,
  ): Promise<DesktopSaveResult | null> {
    const finalPath = targetPath ?? this.sourcePath;
    if (!finalPath) throw new Error(t('hop.save.needsPath'));

    const allowExternalOverwrite = await this.confirmExternalOverwriteIfNeeded(docId, finalPath);
    if (allowExternalOverwrite === null) return null;

    const stagedPath = await this.invoke<string>('prepare_staged_hwpx_save', { targetPath: finalPath });
    try {
      const hwpxBytes = this.exportHwpxBytes();
      await writeFileInChunks(stagedPath, hwpxBytes);
      const result = await this.invoke<DesktopSaveResult>('commit_staged_hwpx_save', {
        docId,
        stagedPath,
        targetPath: finalPath,
        expectedRevision: this.revision,
        allowExternalOverwrite,
      });
      this.applyNativeSaveResult(result);
      this.requiresPasswordForSave = false;
      await this.noteFinderRecentDocument(finalPath);
      return result;
    } finally {
      await remove(stagedPath).catch(() => undefined);
    }
  }

  private async saveDocxThroughStaging(
    docId: string,
    targetPath: string | null,
  ): Promise<DesktopSaveResult | null> {
    const finalPath = targetPath ?? this.sourcePath;
    if (!finalPath) throw new Error(t('hop.save.needsPath'));

    const allowExternalOverwrite = await this.confirmExternalOverwriteIfNeeded(docId, finalPath);
    if (allowExternalOverwrite === null) return null;

    const stagedPath = await this.invoke<string>('prepare_staged_docx_save', { targetPath: finalPath });
    try {
      const docxBytes = await exportWasmToDocx(this as unknown as DocxExportWasm);
      await writeFileInChunks(stagedPath, docxBytes);
      const result = await this.invoke<DesktopSaveResult>('commit_staged_docx_save', {
        docId,
        stagedPath,
        targetPath: finalPath,
        expectedRevision: this.revision,
        allowExternalOverwrite,
      });
      this.applyNativeSaveResult(result);
      this.requiresPasswordForSave = false;
      await this.noteFinderRecentDocument(finalPath);
      return result;
    } finally {
      await remove(stagedPath).catch(() => undefined);
    }
  }

  private async confirmExternalOverwriteIfNeeded(
    docId: string,
    targetPath: string | null,
  ): Promise<boolean | null> {
    const effectivePath = targetPath ?? this.sourcePath;
    const status = await this.invoke<ExternalModificationStatus>('check_external_modification', {
      docId,
      targetPath: effectivePath,
    });
    if (!status.changed) return false;

    const { message } = await import('@tauri-apps/plugin-dialog');
    const overwriteLabel = t('hop.save.overwrite');
    const cancelLabel = t('hop.save.cancelSave');
    const result = await message(
      [
        t('hop.save.externalChanged'),
        status.sourcePath ? t('hop.save.externalFile', { path: status.sourcePath }) : '',
        status.reason ?? '',
        '',
        t('hop.save.externalWarning'),
      ].filter(Boolean).join('\n'),
      {
        title: t('hop.save.externalTitle'),
        kind: 'warning',
        buttons: {
          yes: overwriteLabel,
          no: cancelLabel,
          cancel: t('hop.common.cancel'),
        },
      },
    );

    return result === overwriteLabel || result === 'Yes' ? true : null;
  }

  private async confirmReadyForDocumentReplacement(): Promise<boolean> {
    if (!this.hasUnsavedChanges()) return true;

    const decision = await this.promptUnsavedChanges();
    if (decision === 'cancel') return false;
    if (decision === 'discard') return true;

    try {
      const result = await this.saveCurrentDocumentForSafety();
      return result !== null;
    } catch (error) {
      await this.showError(t('hop.save.failedTitle'), t('hop.save.failedBody', { error: String(error) }));
      return false;
    }
  }

  private async saveCurrentDocumentForSafety(): Promise<DesktopSaveResult | null> {
    if (this.requiresPasswordForSave) {
      return this.saveDocumentAs(
        this.sourceFormat === 'docx' ? 'docx' : this.sourceFormat === 'hwpx' ? 'hwpx' : 'hwp',
      );
    }
    return this.saveDocument();
  }

  private async promptUnsavedChanges(): Promise<'save' | 'discard' | 'cancel'> {
    const { message } = await import('@tauri-apps/plugin-dialog');
    const saveLabel = t('command.file.save.label');
    const discardLabel = t('dialog.unsavedChanges.discardBtn.text');
    const result = await message(
      t('hop.save.confirmPrompt', { name: this.fileName || t('hop.save.currentDocument') }),
      {
        title: t('dialog.unsavedChanges.title'),
        kind: 'warning',
        buttons: {
          yes: saveLabel,
          no: discardLabel,
          cancel: t('hop.common.cancel'),
        },
      },
    );

    if (result === saveLabel || result === 'Yes') return 'save';
    if (result === discardLabel || result === 'No') return 'discard';
    return 'cancel';
  }

  private async showError(title: string, text: string): Promise<void> {
    const { message } = await import('@tauri-apps/plugin-dialog');
    await message(text, {
      title,
      kind: 'error',
      buttons: { ok: t('hop.common.ok') },
    });
  }

  private async writeCurrentHwpToPath(path: string): Promise<void> {
    await writeFileInChunks(path, super.exportHwp());
  }

  private withExtension(path: string, extension: string): string {
    const escaped = extension.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    return new RegExp(`\\.${escaped}$`, 'i').test(path) ? path : `${path}.${extension}`;
  }

  private async readFileForOpen(path: string): Promise<{
    bytes: Uint8Array;
    sourceFingerprint?: SourceFingerprint;
  }> {
    const before = await stat(path);
    const { bytes, contentHash } = await readFileInChunks(path, finiteFileSize(before.size));
    const after = await stat(path);
    const beforeFingerprint = this.statFingerprint(before);
    const afterFingerprint = this.statFingerprint(after);
    if (
      beforeFingerprint &&
      afterFingerprint &&
      (beforeFingerprint.len !== afterFingerprint.len ||
        beforeFingerprint.modifiedMillis !== afterFingerprint.modifiedMillis)
    ) {
      throw new Error(t('hop.save.changedWhileReading'));
    }
    return {
      bytes,
      sourceFingerprint: afterFingerprint
        ? {
            ...afterFingerprint,
            contentHash,
          }
        : undefined,
    };
  }

  private statFingerprint(
    info: Partial<{
      size: number;
      mtime: Date | null;
    }>,
  ): Pick<SourceFingerprint, 'len' | 'modifiedMillis'> | undefined {
    const size = finiteFileSize(info.size);
    const modifiedMillis = info.mtime instanceof Date ? info.mtime.getTime() : undefined;
    if (size === undefined || modifiedMillis === undefined || !Number.isFinite(modifiedMillis)) {
      return undefined;
    }
    return { len: size, modifiedMillis };
  }

  private normalizeDocumentPath(rawPath: string): string {
    const trimmed = rawPath.trim();
    if (!trimmed.toLowerCase().startsWith('file://')) {
      return trimmed;
    }
    try {
      return decodeURIComponent(new URL(trimmed).pathname);
    } catch {
      return trimmed;
    }
  }

  private toUint8Array(raw: ArrayBuffer | Uint8Array | number[]): Uint8Array {
    if (raw instanceof Uint8Array) return raw;
    if (raw instanceof ArrayBuffer) return new Uint8Array(raw);
    return Uint8Array.from(raw);
  }

  private async readCachedRecentDocumentBytes(uri: string): Promise<Uint8Array> {
    const raw = await this.invoke<ArrayBuffer | Uint8Array | number[]>(
      'read_recent_document_cache',
      { path: uri },
    );
    return this.toUint8Array(raw);
  }

  private async readContentUriBytes(
    uri: string,
    hintedFileName: string,
  ): Promise<{ bytes: Uint8Array; syncedCachePath: string | null; fromStoredCache: boolean }> {
    try {
      const directBytes = await readFile(uri);
      if (directBytes.byteLength > 0) {
        return { bytes: directBytes, syncedCachePath: null, fromStoredCache: false };
      }
    } catch {
    }

    const syncedCachePath = cacheContentUriSyncOnAndroid(uri, hintedFileName);
    if (syncedCachePath) {
      await this.recordRecentDocument(uri, hintedFileName, syncedCachePath);
      const syncedBytes = await this.readCachedRecentDocumentBytes(uri);
      return { bytes: syncedBytes, syncedCachePath, fromStoredCache: false };
    }

    const cachedBytes = await this.readCachedRecentDocumentBytes(uri);
    return { bytes: cachedBytes, syncedCachePath: null, fromStoredCache: true };
  }

  private isContentUri(path: string): boolean {
    return path.trim().toLowerCase().startsWith('content://');
  }

  private isAndroidContentDoc(docId: string | null): boolean {
    return Boolean(docId && docId.startsWith('android-'));
  }

  private isVirtualDoc(docId: string | null): boolean {
    return Boolean(docId && (docId.startsWith('android-') || docId.startsWith('remote-')));
  }

  private extractFileNameFromUri(uri: string): string {
    const pathPart = uri.split(/[?#]/, 1)[0] || '';
    const decoded = (() => {
      try {
        return decodeURIComponent(pathPart);
      } catch {
        return pathPart;
      }
    })();
    const lastSegment = decoded.split(/[/:]/).filter(Boolean).pop() || '';
    if (/\.(hwp|hwpx|docx|doc|xlsx|xls|csv|tsv|pptx|ppt)$/i.test(lastSegment)) {
      return lastSegment;
    }
    return 'document.hwp';
  }

  private async openContentUri(
    uri: string,
    options?: OpenDocumentOptions,
  ): Promise<DesktopLoadPayload | null> {
    const fileName =
      options?.fileName?.trim() ||
      resolveAndroidDisplayName(uri) ||
      this.extractFileNameFromUri(uri);
    const { bytes, syncedCachePath, fromStoredCache } = await this.readContentUriBytes(
      uri,
      fileName,
    );
    if (isSpreadsheetFileName(fileName) || (await isXlsxZipBytes(bytes)) || isXlsOle2Bytes(bytes)) {
      window.dispatchEvent(new CustomEvent('hop-open-spreadsheet-bytes', { detail: { bytes, fileName } }));
      return null;
    }
    if (isPresentationFileName(fileName) || (await isPptxZipBytes(bytes)) || isLegacyPptOleBytes(bytes)) {
      window.dispatchEvent(new CustomEvent('hop-open-presentation-bytes', { detail: { bytes, fileName } }));
      return null;
    }
    const previousDocId = this.docId;
    if (previousDocId && this.isAndroidContentDoc(previousDocId)) {
      this.docId = null;
      this.sourcePath = null;
      this.dirty = false;
    }
    const legacyDoc = isDocBytes(bytes);
    const info = await loadDocumentForOpen(this, bytes, fileName, showConversionNotices);
    if (!info) {
      return null;
    }
    this.docId = `android-${Date.now()}`;
    this.sourcePath = legacyDoc ? null : uri;
    this.sourceFormat =
      (await isDocxBytes(bytes)) || detectDocumentFormatFromName(fileName) === 'docx'
        ? 'docx'
        : this.normalizedSourceFormat(super.getSourceFormat());
    if (legacyDoc) this.sourceFormat = 'docx';
    this.revision = 0;
    this.dirty = false;
    this.fileName = fileName;
    this.updateDocumentTitle();
    const cachePath = fromStoredCache
      ? options?.cachePath ?? null
      : syncedCachePath ?? cacheRecentDocumentAsyncOnAndroid(uri, fileName);
    if (!syncedCachePath) {
      await this.recordRecentDocument(uri, fileName, cachePath);
    }
    if (previousDocId && !this.isAndroidContentDoc(previousDocId)) {
      await this.closeNativeDocument(previousDocId);
    }
    return {
      docInfo: info,
      message: t('ui.sbMessage.filePages', { p1: fileName, p2: info.pageCount }),
      sourceBytes: bytes,
    };
  }

  private async saveHwpToContentUri(
    docId: string,
    targetUri: string,
  ): Promise<DesktopSaveResult> {
    const bytes = super.exportHwp();
    await writeFile(targetUri, bytes);
    this.docId = docId;
    this.sourcePath = targetUri;
    this.sourceFormat = 'hwp';
    this.revision += 1;
    this.dirty = false;
    this.requiresPasswordForSave = false;
    this.fileName =
      resolveAndroidDisplayName(targetUri) || this.extractFileNameFromUri(targetUri);
    this.updateDocumentTitle();
    const cachePath = cacheRecentDocumentAsyncOnAndroid(targetUri, this.fileName);
    await this.recordRecentDocument(targetUri, this.fileName, cachePath);
    return {
      docId: this.docId,
      sourcePath: this.sourcePath,
      format: 'hwp',
      revision: this.revision,
      dirty: false,
      warnings: [],
    };
  }

  private async saveDocxToContentUri(
    docId: string,
    targetUri: string,
  ): Promise<DesktopSaveResult> {
    const bytes = await exportWasmToDocx(this as unknown as DocxExportWasm);
    await writeFile(targetUri, bytes);
    this.docId = docId;
    this.sourcePath = targetUri;
    this.sourceFormat = 'docx';
    this.revision += 1;
    this.dirty = false;
    this.requiresPasswordForSave = false;
    this.fileName =
      resolveAndroidDisplayName(targetUri) || this.extractFileNameFromUri(targetUri);
    this.updateDocumentTitle();
    const cachePath = cacheRecentDocumentAsyncOnAndroid(targetUri, this.fileName);
    await this.recordRecentDocument(targetUri, this.fileName, cachePath);
    return {
      docId: this.docId,
      sourcePath: this.sourcePath,
      format: 'docx',
      revision: this.revision,
      dirty: false,
      warnings: [],
    };
  }

  private async saveHwpxToContentUri(
    docId: string,
    targetUri: string,
  ): Promise<DesktopSaveResult> {
    const bytes = this.exportHwpxBytes();
    await writeFile(targetUri, bytes);
    this.docId = docId;
    this.sourcePath = targetUri;
    this.sourceFormat = 'hwpx';
    this.revision += 1;
    this.dirty = false;
    this.requiresPasswordForSave = false;
    this.fileName =
      resolveAndroidDisplayName(targetUri) || this.extractFileNameFromUri(targetUri);
    this.updateDocumentTitle();
    const cachePath = cacheRecentDocumentAsyncOnAndroid(targetUri, this.fileName);
    await this.recordRecentDocument(targetUri, this.fileName, cachePath);
    return {
      docId: this.docId,
      sourcePath: this.sourcePath,
      format: 'hwpx',
      revision: this.revision,
      dirty: false,
      warnings: [],
    };
  }

  exportHwpxBytes(): Uint8Array {
    const proto = Object.getPrototypeOf(TauriBridge.prototype) as {
      exportHwpx?: () => Uint8Array;
    } | null;
    if (typeof proto?.exportHwpx === 'function') {
      return proto.exportHwpx.call(this);
    }
    const candidate = this as unknown as {
      borrowDocumentHandle?: () => { exportHwpx?: () => Uint8Array } | null;
      doc?: { exportHwpx?: () => Uint8Array } | null;
    };
    const handle = candidate.borrowDocumentHandle?.() ?? candidate.doc;
    if (handle && typeof handle.exportHwpx === 'function') {
      return handle.exportHwpx();
    }
    throw new Error('HWPX export is unavailable');
  }

  private normalizedSourceFormat(value: string): DocumentFormat {
    if (value === 'docx') return 'docx';
    return value === 'hwpx' ? 'hwpx' : 'hwp';
  }

  private applyNativeOpenResult(result: NativeOpenResult, sourceFormat = result.format): void {
    this.docId = result.docId;
    this.sourcePath = result.sourcePath ?? null;
    this.sourceFormat = sourceFormat;
    this.revision = result.revision;
    this.dirty = result.dirty;
    this.fileName = result.fileName;
    this.updateDocumentTitle();
  }

  private applyNativeSaveResult(result: DesktopSaveResult): void {
    this.docId = result.docId;
    this.sourcePath = result.sourcePath ?? null;
    this.sourceFormat = result.format;
    this.revision = result.revision;
    this.dirty = result.dirty;
    if (this.sourcePath) {
      this.fileName = this.sourcePath.split(/[\\/]/).pop() || this.fileName;
    }
    this.updateDocumentTitle();
  }

  private suggestedHwpName(): string {
    const name = this.fileName.replace(/\.(hwp|hwpx|docx|doc|md|markdown|txt)$/i, '') || 'document';
    return `${name}.hwp`;
  }

  private suggestedHwpxName(): string {
    const name = this.fileName.replace(/\.(hwp|hwpx|docx|doc|md|markdown|txt)$/i, '') || 'document';
    return `${name}.hwpx`;
  }

  private suggestedDocxName(): string {
    const name = this.fileName.replace(/\.(hwp|hwpx|docx|doc|md|markdown|txt)$/i, '') || 'document';
    return `${name}.docx`;
  }

  private suggestedPdfName(): string {
    const name = this.fileName.replace(/\.(hwp|hwpx|docx|doc|md|markdown|txt)$/i, '') || 'document';
    return `${name}.pdf`;
  }

  private isAndroidPlatform(): boolean {
    return detectDesktopPlatform() === 'android';
  }

  private updateDocumentTitle(): void {
    const title = this.docId
      ? `${this.dirty ? '• ' : ''}${this.fileName || t('hop.window.untitled')} - HOP`
      : 'HOP';
    document.title = title;
    if (this.isAndroidPlatform()) return;
    void getCurrentWindow().setTitle(title).catch(() => {
      console.warn('[TauriBridge] native window title update failed');
    });
  }
}
