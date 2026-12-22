import { fileCommands as upstreamFileCommands } from '@/upstream/commands';
import type { CommandDef, CommandServices } from '@/upstream/commands';
import { detectDocumentFormatFromName, SUPPORTED_FILE_ACCEPT } from '../../core/document-files';
import { exportWasmToDocx, type DocxExportWasm } from '../../core/docx';
import { exportWasmToMarkdown } from '../../core/formats/markdown';
import type { DesktopBridgeApi } from '@/core/tauri-bridge';
import { detectDesktopPlatform } from '@/core/platform';
import { openPrintDialog } from '@/ui/print-dialog';
import { openRecentDocumentsDialog } from '@/ui/recent-documents-dialog';
import { openOrShareFileOnAndroid } from '../../core/android-bridge';
import { newSpreadsheetCommand } from '../../spreadsheet/spreadsheet-commands';
import { newPresentationCommand } from '../../presentation/presentation-commands';
import { exportImagesCommand } from '../../host/deckcraft/export-images';
import { openDriveCommand, saveToDriveCommand } from '../../drive/drive-commands';
import { convertFormatCommand } from './format-convert';
import { replaceUpstreamCommands } from '../replace-upstream-commands';
import { t } from '../../hop-i18n';

type DesktopFileBridge = Pick<
  DesktopBridgeApi,
  | 'openDocumentFromDialog'
  | 'createNewWindow'
  | 'saveDocumentFromCommand'
  | 'saveDocumentAsFromCommand'
  | 'exportPdfFromCommand'
  | 'printCurrentWebview'
> & {
  saveDocumentAsFormatFromCommand?: DesktopBridgeApi['saveDocumentAsFormatFromCommand'];
};

type DesktopRecentBridge = Pick<
  DesktopBridgeApi,
  | 'openDocumentByPath'
  | 'listRecentDocuments'
  | 'clearRecentDocuments'
>;

const upstreamById = new Map(upstreamFileCommands.map((command) => [command.id, command]));
let remoteDocumentSaveHandler: (() => Promise<boolean>) | null = null;

export function registerRemoteDocumentSaveHandler(
  handler: (() => Promise<boolean>) | null,
): void {
  remoteDocumentSaveHandler = handler;
}
// HOP owns save format choices and PDF export through native paths. Browser-only
// commands must be reviewed explicitly instead of arriving through group merge.
const browserOnlyFileCommands = new Set([
  'file:save-as-hwp',
  'file:save-as-hwpx',
  'file:print-to-pdf',
  'file:export-html',
  'file:export-doc',
]);
const adoptedUpstreamCommands = upstreamFileCommands.filter(
  (command) => !browserOnlyFileCommands.has(command.id),
);

function desktopBridge(wasm: unknown): DesktopFileBridge | null {
  if (!wasm || typeof wasm !== 'object') return null;
  const candidate = wasm as Partial<DesktopFileBridge>;
  return typeof candidate.openDocumentFromDialog === 'function'
    && typeof candidate.createNewWindow === 'function'
    && typeof candidate.saveDocumentFromCommand === 'function'
    && typeof candidate.saveDocumentAsFromCommand === 'function'
    && typeof candidate.exportPdfFromCommand === 'function'
    && typeof candidate.printCurrentWebview === 'function'
    ? candidate as DesktopFileBridge
    : null;
}

function recentBridge(wasm: unknown): DesktopRecentBridge | null {
  if (!wasm || typeof wasm !== 'object') return null;
  const candidate = wasm as Partial<DesktopRecentBridge>;
  return typeof candidate.openDocumentByPath === 'function'
    && typeof candidate.listRecentDocuments === 'function'
    && typeof candidate.clearRecentDocuments === 'function'
    ? candidate as DesktopRecentBridge
    : null;
}

function isDocxActive(wasm: unknown): boolean {
  if (!wasm || typeof wasm !== 'object') return false;
  const candidate = wasm as { getSourceFormat?: () => string; fileName?: string };
  return candidate.getSourceFormat?.() === 'docx'
    || detectDocumentFormatFromName(candidate.fileName ?? '') === 'docx';
}

function isHwpxActive(wasm: unknown): boolean {
  if (!wasm || typeof wasm !== 'object') return false;
  const candidate = wasm as { getSourceFormat?: () => string; fileName?: string };
  return candidate.getSourceFormat?.() === 'hwpx'
    || detectDocumentFormatFromName(candidate.fileName ?? '') === 'hwpx';
}

function exportHwpxFromWasm(wasm: unknown): Uint8Array {
  const candidate = wasm as {
    exportHwpxBytes?: () => Uint8Array;
    exportHwpx?: () => Uint8Array;
    borrowDocumentHandle?: () => { exportHwpx?: () => Uint8Array } | null;
    doc?: { exportHwpx?: () => Uint8Array } | null;
  };
  if (typeof candidate.exportHwpxBytes === 'function') {
    return candidate.exportHwpxBytes();
  }
  if (typeof candidate.exportHwpx === 'function') {
    return candidate.exportHwpx();
  }
  const handle = candidate.borrowDocumentHandle?.() ?? candidate.doc;
  if (handle && typeof handle.exportHwpx === 'function') {
    return handle.exportHwpx();
  }
  throw new Error('HWPX export is unavailable');
}

function suggestedFileNameForFormat(wasm: unknown, targetExt: 'hwp' | 'hwpx' | 'docx' | 'md'): string {
  const raw = (wasm as { fileName?: string } | null | undefined)?.fileName?.trim() || 'document';
  const base = raw.replace(/\.(hwp|hwpx|docx|doc|md|markdown|txt)$/i, '') || 'document';
  return `${base}.${targetExt}`;
}

function triggerBlobDownload(bytes: Uint8Array, fileName: string, mime: string): void {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy], { type: mime });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = fileName;
  link.click();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function saveDocxInBrowser(services: CommandServices): Promise<void> {
  const bytes = await exportWasmToDocx(services.wasm as unknown as DocxExportWasm);
  triggerBlobDownload(
    bytes,
    suggestedFileNameForFormat(services.wasm, 'docx'),
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  );
  (services as { documentState?: { markClean?: (reason: string) => void } }).documentState?.markClean?.('save');
  emitStatus(services, t('hop.status.saved'));
}

function saveHwpxInBrowser(services: CommandServices): void {
  const bytes = exportHwpxFromWasm(services.wasm);
  triggerBlobDownload(
    bytes,
    suggestedFileNameForFormat(services.wasm, 'hwpx'),
    'application/hwp+zip',
  );
  (services as { documentState?: { markClean?: (reason: string) => void } }).documentState?.markClean?.('save');
  emitStatus(services, t('hop.status.saved'));
}

function upstream(id: string): CommandDef {
  const command = upstreamById.get(id);
  if (!command) throw new Error(`Upstream file command is missing: ${id}`);
  return command;
}

function withDesktopOverride(id: string, execute: CommandDef['execute']): CommandDef {
  return {
    ...upstream(id),
    execute,
  };
}

function emitStatus(services: CommandServices, message: string): void {
  services.eventBus.emit('desktop-status', message);
}

function reportCommandError(services: CommandServices, action: string, error: unknown): void {
  const message = error instanceof Error ? error.message : String(error);
  emitStatus(services, t('hop.status.actionFailed', { action, message }));
  alert(t('hop.status.actionFailedAlert', { action, message }));
}

async function runDesktopAction(
  services: CommandServices,
  action: string,
  operation: () => Promise<unknown>,
): Promise<void> {
  try {
    await operation();
  } catch (error) {
    reportCommandError(services, action, error);
  }
}

const desktopCommands = new Map<string, CommandDef>([
  ['file:open', withDesktopOverride('file:open', async (services) => {
    const desktop = desktopBridge(services.wasm);
    if (!desktop) {
      const fileInput = typeof document !== 'undefined'
        ? document.getElementById('file-input') as HTMLInputElement | null
        : null;
      if (fileInput && typeof fileInput.click === 'function') {
        fileInput.accept = SUPPORTED_FILE_ACCEPT;
        fileInput.click();
        return;
      }
      return upstream('file:open').execute(services);
    }

    await runDesktopAction(services, t('hop.action.openFile'), async () => {
      services.eventBus.emit('before-document-replace');
      const payload = await desktop.openDocumentFromDialog();
      if (payload) services.eventBus.emit('desktop-document-loaded', payload);
    });
  })],
  ['file:open-recent', withDesktopOverride('file:open-recent', async (services) => {
    const desktop = recentBridge(services.wasm);
    if (!desktop) return upstream('file:open-recent').execute(services);

    await runDesktopAction(services, t('command.file.openRecent.registryLabel'), async () => {
      const documents = await desktop.listRecentDocuments();
      if (documents.length === 0) {
        emitStatus(services, t('hop.status.noRecent'));
        alert(t('hop.status.noRecentAlert'));
        return;
      }

      const selected = await openRecentDocumentsDialog(documents, {
        clearRecentDocuments: () => desktop.clearRecentDocuments(),
      });
      if (!selected) {
        emitStatus(services, t('hop.status.recentClosed'));
        return;
      }

      emitStatus(services, t('hop.status.loadingFile'));
      services.eventBus.emit('before-document-replace');
      const shouldPassOpenOptions =
        detectDesktopPlatform() === 'android' || Boolean(selected.cachePath);
      const payload = shouldPassOpenOptions
        ? await desktop.openDocumentByPath(selected.path, {
            fileName: selected.fileName,
            cachePath: selected.cachePath,
          })
        : await desktop.openDocumentByPath(selected.path);
      if (payload) services.eventBus.emit('desktop-document-loaded', payload);
    });
  })],
  ['file:clear-recent', withDesktopOverride('file:clear-recent', async (services) => {
    const desktop = recentBridge(services.wasm);
    if (!desktop) return upstream('file:clear-recent').execute(services);

    await runDesktopAction(services, t('hop.action.clearRecent'), async () => {
      await desktop.clearRecentDocuments();
      emitStatus(services, t('hop.status.recentCleared'));
    });
  })],
  ['file:save', withDesktopOverride('file:save', async (services) => {
    if (remoteDocumentSaveHandler) {
      let handled = false;
      await runDesktopAction(services, t('command.file.save.label'), async () => {
        emitStatus(services, t('hop.status.saving'));
        handled = await remoteDocumentSaveHandler!();
      });
      if (handled) return;
    }
    const desktop = desktopBridge(services.wasm);
    if (!desktop) {
      if (isDocxActive(services.wasm)) {
        await runDesktopAction(services, t('command.file.save.label'), () => saveDocxInBrowser(services));
        return;
      }
      if (isHwpxActive(services.wasm)) {
        await runDesktopAction(services, t('command.file.save.label'), async () => saveHwpxInBrowser(services));
        return;
      }
      return upstream('file:save').execute(services);
    }

    await runDesktopAction(services, t('command.file.save.label'), async () => {
      emitStatus(services, t('hop.status.saving'));
      const result = await desktop.saveDocumentFromCommand();
      if (result) {
        services.eventBus.emit('desktop-document-saved', result);
        emitStatus(services, t('hop.status.saved'));
      }
    });
  })],
  ['file:save-as', withDesktopOverride('file:save-as', async (services) => {
    const desktop = desktopBridge(services.wasm);
    if (!desktop) {
      if (isDocxActive(services.wasm)) {
        await runDesktopAction(services, t('command.file.saveAs.registryLabel'), () => saveDocxInBrowser(services));
        return;
      }
      if (isHwpxActive(services.wasm)) {
        await runDesktopAction(services, t('command.file.saveAs.registryLabel'), async () => saveHwpxInBrowser(services));
        return;
      }
      return upstream('file:save-as').execute(services);
    }

    await runDesktopAction(services, t('command.file.saveAs.registryLabel'), async () => {
      emitStatus(services, t('hop.status.savingAs'));
      const result = await desktop.saveDocumentAsFromCommand();
      if (result) {
        services.eventBus.emit('desktop-document-saved', result);
        emitStatus(services, t('hop.status.saved'));
      }
    });
  })],
  ['file:print', withDesktopOverride('file:print', async (services) => {
    await runPrintableDialog(services, desktopBridge(services.wasm));
  })],
]);

async function runPrintableDialog(
  services: CommandServices,
  desktop: DesktopFileBridge | null,
): Promise<void> {
  const statusEl = document.getElementById('sb-message');
  const previousStatus = statusEl?.textContent || '';

  try {
    await openPrintDialog(services.wasm, {
      onStatus: (message) => {
        if (statusEl) statusEl.textContent = message;
        emitStatus(services, message);
      },
      print: desktop ? (_jobName, orientation) => desktop.printCurrentWebview(undefined, orientation) : undefined,
    });
    if (statusEl) statusEl.textContent = previousStatus;
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    if (statusEl) statusEl.textContent = t('hop.status.printFailed', { message });
    alert(t('hop.status.printFailedAlert', { message }));
  }
}

const hopOnlyCommands: CommandDef[] = [
  {
    id: 'file:new-docx',
    label: t('hop.menu.newDocx'),
    execute(services) {
      services.eventBus.emit('create-new-docx-document');
    },
  },
  {
    id: 'file:save-as-docx',
    label: t('hop.menu.saveAsDocx'),
    canExecute: (ctx) => ctx.hasDocument,
    async execute(services) {
      const desktop = desktopBridge(services.wasm);
      if (desktop?.saveDocumentAsFormatFromCommand) {
        await runDesktopAction(services, t('hop.menu.saveAsDocx'), async () => {
          emitStatus(services, t('hop.status.savingAs'));
          const result = await desktop.saveDocumentAsFormatFromCommand!('docx');
          if (result) {
            services.eventBus.emit('desktop-document-saved', result);
            emitStatus(services, t('hop.status.saved'));
          }
        });
        return;
      }
      if (desktop) {
        await runDesktopAction(services, t('hop.menu.saveAsDocx'), async () => {
          emitStatus(services, t('hop.status.savingAs'));
          const result = await desktop.saveDocumentAsFromCommand();
          if (result) {
            services.eventBus.emit('desktop-document-saved', result);
            emitStatus(services, t('hop.status.saved'));
          }
        });
        return;
      }
      await runDesktopAction(services, t('hop.menu.saveAsDocx'), () => saveDocxInBrowser(services));
    },
  },
  {
    id: 'file:save-as-hwp',
    label: t('hop.menu.saveAsHwp'),
    canExecute: (ctx) => ctx.hasDocument,
    async execute(services) {
      const desktop = desktopBridge(services.wasm);
      if (desktop?.saveDocumentAsFormatFromCommand) {
        await runDesktopAction(services, t('hop.menu.saveAsHwp'), async () => {
          emitStatus(services, t('hop.status.savingAs'));
          const result = await desktop.saveDocumentAsFormatFromCommand!('hwp');
          if (result) {
            services.eventBus.emit('desktop-document-saved', result);
            emitStatus(services, t('hop.status.saved'));
          }
        });
        return;
      }
      if (desktop) {
        await runDesktopAction(services, t('hop.menu.saveAsHwp'), async () => {
          emitStatus(services, t('hop.status.savingAs'));
          const result = await desktop.saveDocumentAsFromCommand();
          if (result) {
            services.eventBus.emit('desktop-document-saved', result);
            emitStatus(services, t('hop.status.saved'));
          }
        });
        return;
      }
      await runDesktopAction(services, t('hop.menu.saveAsHwp'), async () => {
        const bytes = (services.wasm as { exportHwp(): Uint8Array }).exportHwp();
        triggerBlobDownload(bytes, suggestedFileNameForFormat(services.wasm, 'hwp'), 'application/x-hwp');
        (services as { documentState?: { markClean?: (reason: string) => void } }).documentState?.markClean?.('save');
        emitStatus(services, t('hop.status.saved'));
      });
    },
  },
  {
    id: 'file:save-as-hwpx',
    label: t('hop.menu.saveAsHwpx'),
    canExecute: (ctx) => ctx.hasDocument,
    async execute(services) {
      const desktop = desktopBridge(services.wasm);
      if (desktop?.saveDocumentAsFormatFromCommand) {
        await runDesktopAction(services, t('hop.menu.saveAsHwpx'), async () => {
          emitStatus(services, t('hop.status.savingAs'));
          const result = await desktop.saveDocumentAsFormatFromCommand!('hwpx');
          if (result) {
            services.eventBus.emit('desktop-document-saved', result);
            emitStatus(services, t('hop.status.saved'));
          }
        });
        return;
      }
      if (desktop) {
        await runDesktopAction(services, t('hop.menu.saveAsHwpx'), async () => {
          emitStatus(services, t('hop.status.savingAs'));
          const result = await desktop.saveDocumentAsFromCommand();
          if (result) {
            services.eventBus.emit('desktop-document-saved', result);
            emitStatus(services, t('hop.status.saved'));
          }
        });
        return;
      }
      await runDesktopAction(services, t('hop.menu.saveAsHwpx'), async () => {
        saveHwpxInBrowser(services);
      });
    },
  },
  {
    id: 'file:new-window',
    label: t('hop.menu.newWindow'),
    shortcutLabel: 'Ctrl+Shift+N',
    async execute(services) {
      if (detectDesktopPlatform() === 'android') {
        services.eventBus.emit('create-new-tab');
        return;
      }
      const desktop = desktopBridge(services.wasm);
      if (!desktop) {
        window.open(window.location.href, '_blank');
        return;
      }
      await runDesktopAction(services, t('hop.action.openNewWindow'), () => desktop.createNewWindow());
    },
  },
  {
    id: 'file:export-pdf',
    label: t('hop.menu.exportPdf'),
    canExecute: (ctx) => ctx.hasDocument,
    async execute(services) {
      const desktop = desktopBridge(services.wasm);
      if (!desktop) {
        alert(t('hop.status.pdfDesktopOnly'));
        return;
      }

      if (detectDesktopPlatform() === 'android') {
        await runPrintableDialog(services, desktop);
        return;
      }

      await runDesktopAction(services, t('hop.menu.exportPdf'), async () => {
        emitStatus(services, t('hop.status.exportingPdf'));
        const jobId = await desktop.exportPdfFromCommand();
        if (jobId) emitStatus(services, t('hop.status.exportedPdf'));
      });
    },
  },
  {
    id: 'file:export-markdown',
    label: t('hop.menu.exportMarkdown'),
    canExecute: (ctx) => ctx.hasDocument,
    async execute(services) {
      await runDesktopAction(services, t('hop.menu.exportMarkdown'), async () => {
        const md = exportWasmToMarkdown(services.wasm as unknown as DocxExportWasm);
        const bytes = new TextEncoder().encode(md);
        const fileName = suggestedFileNameForFormat(services.wasm, 'md');
        if (detectDesktopPlatform() === 'android' && openOrShareFileOnAndroid(bytes, fileName, 'text/markdown', 'share')) {
          emitStatus(services, t('hop.status.saved'));
          return;
        }
        triggerBlobDownload(bytes, fileName, 'text/markdown;charset=utf-8');
        emitStatus(services, t('hop.status.saved'));
      });
    },
  },
  openDriveCommand,
  saveToDriveCommand,
  newSpreadsheetCommand,
  newPresentationCommand,
  exportImagesCommand,
  convertFormatCommand,
];

export const fileCommands: CommandDef[] = [
  ...replaceUpstreamCommands(adoptedUpstreamCommands, [...desktopCommands.values()]),
  ...hopOnlyCommands,
];
