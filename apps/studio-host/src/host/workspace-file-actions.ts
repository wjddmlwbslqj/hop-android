/**
 * Sheet / slide workspace file flows driven from the shell (main.ts keeps only thin hooks):
 *  - jr-01 / jr-04: open xlsx/pptx bytes from every entry point with the dirty guard and a localized failure toast;
 *  - slide-06: Ctrl+S / Ctrl+Shift+S / Ctrl+O / Ctrl+N (Alt+N) inside the workspaces.
 */
import { t } from '../hop-i18n';
import { showConfirm, showToast } from '@/upstream/ui';
import type { WorkspaceFileAction } from '../command/global-shortcut-policy';
import { openWorkspaceFile, type WorkspaceOpenTarget } from '../core/workspace-file-open';

export type WorkspaceMode = 'spreadsheet' | 'presentation';

interface WorkspaceHostLike extends WorkspaceOpenTarget {
  openBlank(): void;
}

export interface WorkspaceFileActionDeps {
  getHost(mode: WorkspaceMode): WorkspaceHostLike | null;
  runCommand(mode: WorkspaceMode, id: string): void;
  /** the workspace's own Open picker (same path as its ribbon Open button) */
  openPicker(mode: WorkspaceMode): void;
  /** switch the app chrome to the workspace after a successful open */
  showWorkspace(mode: WorkspaceMode): void;
  setStatus(message: string): void;
}

/** The discard dialog each workspace's own Open path uses (slides: `PresentationHostOptions.confirmDiscard`). */
export function confirmWorkspaceDiscard(mode: WorkspaceMode): Promise<boolean> {
  return mode === 'spreadsheet'
    ? showConfirm(t('hop.shellJourneys.sheetDiscardTitle'), t('hop.shellJourneys.sheetDiscardMessage'))
    : showConfirm(t('hop.slideSheetLink.discardTitle'), t('hop.slideSheetLink.discardMessage'));
}

export function createWorkspaceFileActions(deps: WorkspaceFileActionDeps) {
  return {
    async openBytes(mode: WorkspaceMode, bytes: Uint8Array, fileName: string): Promise<void> {
      const host = deps.getHost(mode);
      if (!host) return;
      const result = await openWorkspaceFile(host, bytes, fileName, {
        confirmDiscard: () => confirmWorkspaceDiscard(mode),
        notifyFailure: (message) => {
          deps.setStatus(message);
          showToast({ message });
        },
        translate: (key, params) => t(key, params),
      });
      if (result === 'opened') deps.showWorkspace(mode);
    },
    async run(mode: WorkspaceMode, action: WorkspaceFileAction): Promise<void> {
      if (action.kind === 'command') return deps.runCommand(mode, action.id);
      if (action.kind === 'open') return deps.openPicker(mode);
      const host = deps.getHost(mode);
      if (!host) return;
      if (!host.isDirty() || await confirmWorkspaceDiscard(mode)) host.openBlank();
    },
  };
}
