import { showConfirm, showToast } from '@/upstream/ui';
import { t } from '../hop-i18n';
import type { DriveClient } from './drive-client';
import { openDriveConnectDialog } from './drive-connect-dialog';
import { buildEntryRow, buildMountRow } from './drive-explorer-rows';
import { DriveExplorerState, type DriveExplorerMode } from './drive-explorer-state';
import { openDriveTextPrompt } from './drive-prompt';
import type { DriveEntry, DriveMountSummary, DriveWorkspaceMode } from './drive-types';

export interface DriveExplorerSaveChoice {
  mount: DriveMountSummary;
  parentId: string;
  fileName: string;
  format: string;
}

export interface DriveExplorerModalOptions {
  mode: DriveExplorerMode;
  workspace?: DriveWorkspaceMode;
  preferredMountId?: string | null;
  defaultFileName?: string;
  defaultFormat?: string;
  onOpenFile?: (mount: DriveMountSummary, entry: DriveEntry) => Promise<boolean>;
  onSaveHere?: (choice: DriveExplorerSaveChoice) => Promise<void>;
  onMountsChanged?: () => void;
}

function saveFormatsForWorkspace(workspace: DriveWorkspaceMode = 'document'): Array<{ value: string; label: string }> {
  if (workspace === 'spreadsheet') {
    return [
      { value: 'xlsx', label: 'XLSX' },
      { value: 'csv', label: 'CSV' },
    ];
  }
  if (workspace === 'presentation') {
    return [{ value: 'pptx', label: 'PPTX' }];
  }
  return [
    { value: 'docx', label: 'DOCX' },
    { value: 'hwpx', label: 'HWPX' },
    { value: 'hwp', label: 'HWP' },
  ];
}

export function openDriveExplorerModal(
  client: DriveClient,
  options: DriveExplorerModalOptions,
): Promise<boolean> {
  return new Promise((resolve) => {
    document.getElementById('hop-drive-explorer-backdrop')?.remove();

    const state = new DriveExplorerState();
    let closed = false;
    let loadSeq = 0;

    const backdrop = document.createElement('div');
    backdrop.id = 'hop-drive-explorer-backdrop';
    backdrop.className = 'hop-drive-backdrop';

    const dialog = document.createElement('div');
    dialog.className = 'hop-drive-dialog hop-drive-explorer-dialog';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');
    dialog.tabIndex = -1;

    const header = document.createElement('div');
    header.className = 'hop-drive-dialog-header';
    const heading = document.createElement('h2');
    heading.className = 'hop-drive-dialog-title';
    heading.textContent =
      options.mode === 'save-as' ? t('hop.drive.explorerSaveTitle') : t('hop.drive.explorerTitle');
    const closeX = document.createElement('button');
    closeX.type = 'button';
    closeX.className = 'hop-drive-icon-btn';
    closeX.textContent = '×';
    closeX.setAttribute('aria-label', t('hop.drive.closeBtn'));
    header.append(heading, closeX);

    const layout = document.createElement('div');
    layout.className = 'hop-drive-explorer-layout';

    const sidebar = document.createElement('aside');
    sidebar.className = 'hop-drive-sidebar';
    const sidebarHead = document.createElement('div');
    sidebarHead.className = 'hop-drive-sidebar-head';
    const mountsLabel = document.createElement('span');
    mountsLabel.textContent = t('hop.drive.mountsTitle');
    const addMountBtn = document.createElement('button');
    addMountBtn.type = 'button';
    addMountBtn.className = 'hop-drive-btn hop-drive-btn-primary hop-drive-btn-sm';
    addMountBtn.textContent = t('hop.drive.addMountBtn');
    sidebarHead.append(mountsLabel, addMountBtn);
    const mountList = document.createElement('div');
    mountList.className = 'hop-drive-mount-list';
    sidebar.append(sidebarHead, mountList);

    const main = document.createElement('div');
    main.className = 'hop-drive-main';

    const toolbar = document.createElement('div');
    toolbar.className = 'hop-drive-toolbar';
    const breadcrumbs = document.createElement('nav');
    breadcrumbs.className = 'hop-drive-breadcrumbs';
    const toolbarRight = document.createElement('div');
    toolbarRight.className = 'hop-drive-toolbar-actions';

    const searchInput = document.createElement('input');
    searchInput.type = 'search';
    searchInput.className = 'hop-drive-input hop-drive-search';
    searchInput.placeholder = t('hop.drive.searchPlaceholder');

    const filterLabel = document.createElement('label');
    filterLabel.className = 'hop-drive-check';
    const filterCheck = document.createElement('input');
    filterCheck.type = 'checkbox';
    filterCheck.checked = options.mode === 'browse';
    const filterSpan = document.createElement('span');
    filterSpan.textContent = t('hop.drive.supportedOnly');
    filterLabel.append(filterCheck, filterSpan);

    const refreshBtn = document.createElement('button');
    refreshBtn.type = 'button';
    refreshBtn.className = 'hop-drive-btn hop-drive-btn-sm';
    refreshBtn.textContent = t('hop.drive.refreshBtn');

    const newFolderBtn = document.createElement('button');
    newFolderBtn.type = 'button';
    newFolderBtn.className = 'hop-drive-btn hop-drive-btn-sm';
    newFolderBtn.textContent = t('hop.drive.newFolderBtn');

    toolbarRight.append(searchInput, filterLabel, refreshBtn, newFolderBtn);
    toolbar.append(breadcrumbs, toolbarRight);

    const entryList = document.createElement('div');
    entryList.className = 'hop-drive-entry-list';
    main.append(toolbar, entryList);

    layout.append(sidebar, main);

    const saveBar = document.createElement('div');
    saveBar.className = 'hop-drive-save-bar';
    saveBar.hidden = options.mode !== 'save-as';

    const saveNameLabel = document.createElement('label');
    saveNameLabel.className = 'hop-drive-save-field';
    const saveNameSpan = document.createElement('span');
    saveNameSpan.textContent = t('hop.drive.saveFileNameLabel');
    const saveNameInput = document.createElement('input');
    saveNameInput.type = 'text';
    saveNameInput.className = 'hop-drive-input';
    saveNameInput.value = options.defaultFileName ?? '';
    saveNameLabel.append(saveNameSpan, saveNameInput);

    const saveFormatLabel = document.createElement('label');
    saveFormatLabel.className = 'hop-drive-save-format';
    const saveFormatSpan = document.createElement('span');
    saveFormatSpan.textContent = t('hop.drive.saveFormatLabel');
    const saveFormatSelect = document.createElement('select');
    saveFormatSelect.className = 'hop-drive-input';
    for (const fmt of saveFormatsForWorkspace(options.workspace)) {
      const opt = document.createElement('option');
      opt.value = fmt.value;
      opt.textContent = fmt.label;
      if (fmt.value === options.defaultFormat) opt.selected = true;
      saveFormatSelect.appendChild(opt);
    }
    saveFormatLabel.append(saveFormatSpan, saveFormatSelect);

    const saveHereBtn = document.createElement('button');
    saveHereBtn.type = 'button';
    saveHereBtn.className = 'hop-drive-btn hop-drive-btn-primary';
    saveHereBtn.textContent = t('hop.drive.saveHereBtn');
    saveBar.append(saveNameLabel, saveFormatLabel, saveHereBtn);

    const footer = document.createElement('div');
    footer.className = 'hop-drive-dialog-footer';
    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.className = 'hop-drive-btn';
    closeBtn.textContent = t('hop.drive.closeBtn');
    footer.appendChild(closeBtn);

    dialog.append(header, layout, saveBar, footer);
    backdrop.appendChild(dialog);
    document.body.appendChild(backdrop);

    const finish = (ok: boolean) => {
      if (closed) return;
      closed = true;
      window.removeEventListener('keydown', onKeyDown, true);
      backdrop.remove();
      resolve(ok);
    };

    const selectedMount = (): DriveMountSummary | undefined => {
      const snap = state.snapshot();
      return snap.mounts.find((m) => m.id === snap.selectedMountId);
    };

    const render = () => {
      const snap = state.snapshot();
      mountList.replaceChildren();
      if (snap.mounts.length === 0) {
        const emptyMounts = document.createElement('p');
        emptyMounts.className = 'hop-drive-empty';
        emptyMounts.textContent = t('hop.drive.noMountsHint');
        mountList.appendChild(emptyMounts);
      } else {
        for (const mount of snap.mounts) {
          mountList.appendChild(
            buildMountRow(mount, mount.id === snap.selectedMountId, {
              onSelect: (id) => {
                state.selectMount(id, t('hop.drive.rootCrumb'));
                render();
                void loadFolder();
              },
              onTest: (m) => void handleTestMount(m),
              onRemove: (m) => void handleRemoveMount(m),
            }),
          );
        }
      }

      breadcrumbs.replaceChildren();
      snap.breadcrumbs.forEach((crumb, idx) => {
        if (idx > 0) {
          const sep = document.createElement('span');
          sep.className = 'hop-drive-crumb-sep';
          sep.textContent = '/';
          breadcrumbs.appendChild(sep);
        }
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = `hop-drive-crumb${idx === snap.breadcrumbs.length - 1 ? ' is-active' : ''}`;
        btn.textContent = idx === 0 ? `${crumb.name}` : crumb.name;
        btn.addEventListener('click', () => {
          state.navigateBreadcrumb(idx);
          render();
          void loadFolder();
        });
        breadcrumbs.appendChild(btn);
      });

      const hasMount = Boolean(snap.selectedMountId);
      refreshBtn.disabled = !hasMount || snap.loading;
      newFolderBtn.disabled = !hasMount || snap.loading;
      saveHereBtn.disabled = !hasMount || snap.loading || !saveNameInput.value.trim();

      entryList.replaceChildren();
      if (!client.isAvailable()) {
        entryList.appendChild(msgBox(t('hop.drive.desktopRequired'), true));
        return;
      }
      if (!hasMount) {
        entryList.appendChild(msgBox(t('hop.drive.noMountsHint'), false));
        return;
      }
      if (snap.loading) {
        entryList.appendChild(msgBox(t('hop.drive.loadingFolder'), false));
        return;
      }
      if (snap.error) {
        entryList.appendChild(msgBox(snap.error, true));
        return;
      }
      if (snap.entries.length === 0) {
        entryList.appendChild(msgBox(t('hop.drive.emptyFolder'), false));
        return;
      }
      for (const entry of snap.entries) {
        entryList.appendChild(
          buildEntryRow(entry, options.mode === 'save-as', {
            onOpen: (item) => {
              if (item.isFolder) {
                state.enterFolder(item);
                render();
                void loadFolder();
                return;
              }
              const mount = selectedMount();
              if (!mount || !options.onOpenFile) return;
              void options.onOpenFile(mount, item).then((opened) => {
                if (opened) finish(true);
              });
            },
            onRename: (item) => void handleRename(item),
            onDelete: (item) => void handleDelete(item),
          }),
        );
      }
    };

    const loadFolder = async () => {
      const mount = selectedMount();
      const folder = state.currentFolder();
      if (!mount || !folder || !client.isAvailable()) {
        render();
        return;
      }
      const seq = ++loadSeq;
      state.setLoading(true);
      render();
      try {
        const res = await client.listEntries(mount.id, folder.id);
        if (seq !== loadSeq || closed) return;
        state.setEntries(res.entries);
      } catch (err) {
        if (seq !== loadSeq || closed) return;
        state.setError(err instanceof Error ? err.message : String(err));
      }
      render();
    };

    const reloadMounts = async (preferMountId?: string | null) => {
      if (!client.isAvailable()) {
        state.setMounts([]);
        state.resetForOpen(options.mode, preferMountId, t('hop.drive.rootCrumb'));
        render();
        return;
      }
      try {
        const mounts = await client.listMounts();
        state.setMounts(mounts, t('hop.drive.rootCrumb'));
        state.resetForOpen(options.mode, preferMountId, t('hop.drive.rootCrumb'));
        filterCheck.checked = state.snapshot().onlySupported;
        render();
        await loadFolder();
      } catch (err) {
        state.setError(err instanceof Error ? err.message : String(err));
        render();
      }
    };

    const handleTestMount = async (mount: DriveMountSummary) => {
      showToast({ message: t('hop.drive.testingMount') });
      try {
        const res = await client.testMount(mount.id);
        showToast({ message: res.message });
        await reloadMounts(mount.id);
        options.onMountsChanged?.();
      } catch (err) {
        showToast({ message: t('hop.drive.actionFailed', { error: err instanceof Error ? err.message : String(err) }) });
      }
    };

    const handleRemoveMount = async (mount: DriveMountSummary) => {
      const confirmed = await showConfirm(
        t('hop.drive.removeMountConfirmTitle'),
        t('hop.drive.removeMountConfirmMsg', { name: mount.name }),
      );
      if (!confirmed) return;
      try {
        await client.removeMount(mount.id);
        options.onMountsChanged?.();
        await reloadMounts();
      } catch (err) {
        showToast({ message: t('hop.drive.actionFailed', { error: err instanceof Error ? err.message : String(err) }) });
      }
    };

    const handleRename = async (entry: DriveEntry) => {
      const mount = selectedMount();
      if (!mount) return;
      const nextName = await openDriveTextPrompt({
        title: t('hop.drive.renamePromptTitle'),
        initialValue: entry.name,
      });
      if (!nextName || nextName === entry.name) return;
      try {
        await client.renameEntry(mount.id, entry.id, nextName);
        showToast({ message: t('hop.drive.renamedItem', { name: nextName }) });
        await loadFolder();
      } catch (err) {
        showToast({ message: t('hop.drive.actionFailed', { error: err instanceof Error ? err.message : String(err) }) });
      }
    };

    const handleDelete = async (entry: DriveEntry) => {
      const mount = selectedMount();
      if (!mount) return;
      const confirmed = await showConfirm(
        t('hop.drive.deleteConfirmTitle'),
        t('hop.drive.deleteConfirmMsg', { name: entry.name }),
      );
      if (!confirmed) return;
      try {
        await client.deleteEntry(mount.id, entry.id);
        showToast({ message: t('hop.drive.deletedItem', { name: entry.name }) });
        await loadFolder();
      } catch (err) {
        showToast({ message: t('hop.drive.actionFailed', { error: err instanceof Error ? err.message : String(err) }) });
      }
    };

    addMountBtn.addEventListener('click', async () => {
      const added = await openDriveConnectDialog(client);
      if (!added) return;
      showToast({ message: t('hop.drive.oauthSuccess', { name: added.name }) });
      options.onMountsChanged?.();
      await reloadMounts(added.id);
    });

    newFolderBtn.addEventListener('click', async () => {
      const mount = selectedMount();
      const folder = state.currentFolder();
      if (!mount || !folder) return;
      const folderName = await openDriveTextPrompt({
        title: t('hop.drive.newFolderPromptTitle'),
        placeholder: t('hop.drive.newFolderPromptPlaceholder'),
      });
      if (!folderName) return;
      try {
        await client.createFolder(mount.id, folder.id, folderName);
        showToast({ message: t('hop.drive.createdFolder', { name: folderName }) });
        await loadFolder();
      } catch (err) {
        showToast({ message: t('hop.drive.actionFailed', { error: err instanceof Error ? err.message : String(err) }) });
      }
    });

    refreshBtn.addEventListener('click', () => void loadFolder());
    searchInput.addEventListener('input', () => {
      state.setSearchQuery(searchInput.value);
      render();
    });
    filterCheck.addEventListener('change', () => {
      state.setOnlySupported(filterCheck.checked);
      render();
    });
    saveNameInput.addEventListener('input', () => {
      saveHereBtn.disabled = !selectedMount() || !saveNameInput.value.trim();
    });

    saveHereBtn.addEventListener('click', async () => {
      const mount = selectedMount();
      const folder = state.currentFolder();
      if (!mount || !folder || !options.onSaveHere) return;
      saveHereBtn.disabled = true;
      saveHereBtn.textContent = t('hop.drive.savingHere');
      try {
        await options.onSaveHere({
          mount,
          parentId: folder.id,
          fileName: saveNameInput.value.trim(),
          format: saveFormatSelect.value,
        });
        finish(true);
      } catch (err) {
        saveHereBtn.disabled = false;
        saveHereBtn.textContent = t('hop.drive.saveHereBtn');
        showToast({ message: t('hop.drive.saveFailed', { error: err instanceof Error ? err.message : String(err) }) });
      }
    });

    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key !== 'Escape') return;
      if (document.getElementById('hop-drive-connect-backdrop') || document.getElementById('hop-drive-prompt-backdrop')) {
        return;
      }
      event.preventDefault();
      event.stopPropagation();
      finish(false);
    };
    closeX.addEventListener('click', () => finish(false));
    closeBtn.addEventListener('click', () => finish(false));
    backdrop.addEventListener('click', (event) => {
      if (event.target === backdrop) finish(false);
    });
    window.addEventListener('keydown', onKeyDown, true);

    render();
    void reloadMounts(options.preferredMountId);
    dialog.focus();
  });
}

function msgBox(text: string, isError: boolean): HTMLElement {
  const el = document.createElement('div');
  el.className = `hop-drive-empty${isError ? ' is-error' : ''}`;
  el.textContent = text;
  return el;
}
