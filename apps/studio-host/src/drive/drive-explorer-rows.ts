import { getLocale, t } from '../hop-i18n';
import {
  classifyDriveFile,
  formatFileSize,
  formatModifiedDate,
  providerLabelKey,
  type DriveEntry,
  type DriveMountSummary,
} from './drive-types';

export interface EntryRowActions {
  onOpen(entry: DriveEntry): void;
  onRename(entry: DriveEntry): void;
  onDelete(entry: DriveEntry): void;
}

export interface MountRowActions {
  onSelect(mountId: string): void;
  onTest(mount: DriveMountSummary): void;
  onRemove(mount: DriveMountSummary): void;
}

export function badgeForEntry(entry: DriveEntry): string | null {
  if (entry.isFolder) return t('hop.drive.folderLabel');
  if (entry.exportExtension === 'docx') return t('hop.drive.badgeGoogleDocs');
  if (entry.exportExtension === 'xlsx') return t('hop.drive.badgeGoogleSheets');
  if (entry.exportExtension === 'pptx') return t('hop.drive.badgeGoogleSlides');
  const ext = entry.name.split('.').pop()?.toUpperCase();
  const kind = classifyDriveFile(entry);
  if (kind === 'unsupported') return t('hop.drive.unsupportedLabel');
  return ext && ext.length <= 6 ? ext : kind.toUpperCase();
}

export function buildMountRow(
  mount: DriveMountSummary,
  selected: boolean,
  actions: MountRowActions,
): HTMLElement {
  const card = document.createElement('div');
  card.className = `hop-drive-mount-item${selected ? ' is-selected' : ''}`;

  const mainBtn = document.createElement('button');
  mainBtn.type = 'button';
  mainBtn.className = 'hop-drive-mount-select';
  mainBtn.addEventListener('click', () => actions.onSelect(mount.id));

  const titleEl = document.createElement('span');
  titleEl.className = 'hop-drive-mount-name';
  titleEl.textContent = mount.name;

  const subEl = document.createElement('span');
  subEl.className = 'hop-drive-mount-sub';
  const kindLabel = t(providerLabelKey(mount.kind));
  subEl.textContent = mount.accountLabel ? `${kindLabel} · ${mount.accountLabel}` : kindLabel;

  mainBtn.append(titleEl, subEl);

  const controls = document.createElement('div');
  controls.className = 'hop-drive-mount-controls';

  const testBtn = document.createElement('button');
  testBtn.type = 'button';
  testBtn.className = 'hop-drive-mini-btn';
  testBtn.textContent = t('hop.drive.testMountBtn');
  testBtn.addEventListener('click', () => actions.onTest(mount));

  const removeBtn = document.createElement('button');
  removeBtn.type = 'button';
  removeBtn.className = 'hop-drive-mini-btn is-danger';
  removeBtn.textContent = t('hop.drive.removeMountBtn');
  removeBtn.addEventListener('click', () => actions.onRemove(mount));

  controls.append(testBtn, removeBtn);
  card.append(mainBtn, controls);
  return card;
}

export function buildEntryRow(
  entry: DriveEntry,
  saveAsMode: boolean,
  actions: EntryRowActions,
): HTMLElement {
  const row = document.createElement('div');
  row.className = `hop-drive-entry-row${entry.isFolder ? ' is-folder' : ''}`;

  const kind = classifyDriveFile(entry);
  const canOpen = entry.isFolder || (!saveAsMode && kind !== 'unsupported');

  const mainBtn = document.createElement('button');
  mainBtn.type = 'button';
  mainBtn.className = 'hop-drive-entry-main';
  mainBtn.disabled = !canOpen;
  mainBtn.addEventListener('click', () => {
    if (canOpen) actions.onOpen(entry);
  });

  const icon = document.createElement('span');
  icon.className = 'hop-drive-entry-icon';
  icon.textContent = entry.isFolder ? '📁' : kind === 'spreadsheet' ? '📊' : kind === 'presentation' ? '📽️' : kind === 'document' ? '📄' : '📎';

  const textWrap = document.createElement('span');
  textWrap.className = 'hop-drive-entry-text';

  const nameEl = document.createElement('span');
  nameEl.className = 'hop-drive-entry-name';
  nameEl.textContent = entry.name;

  const metaParts: string[] = [];
  const badge = badgeForEntry(entry);
  if (badge) metaParts.push(badge);
  const sizeStr = formatFileSize(entry.size);
  if (sizeStr) metaParts.push(sizeStr);
  const dateStr = formatModifiedDate(entry.modifiedTime, getLocale());
  if (dateStr) metaParts.push(dateStr);

  const metaEl = document.createElement('span');
  metaEl.className = 'hop-drive-entry-meta';
  metaEl.textContent = metaParts.join(' · ');

  textWrap.append(nameEl, metaEl);
  mainBtn.append(icon, textWrap);

  const rowActions = document.createElement('div');
  rowActions.className = 'hop-drive-entry-actions';

  if (!saveAsMode && (entry.isFolder || kind !== 'unsupported')) {
    const openBtn = document.createElement('button');
    openBtn.type = 'button';
    openBtn.className = 'hop-drive-mini-btn';
    openBtn.textContent = t('hop.drive.openItemBtn');
    openBtn.addEventListener('click', () => actions.onOpen(entry));
    rowActions.appendChild(openBtn);
  }

  if (!entry.readOnly) {
    const renameBtn = document.createElement('button');
    renameBtn.type = 'button';
    renameBtn.className = 'hop-drive-mini-btn';
    renameBtn.textContent = t('hop.drive.renameItemBtn');
    renameBtn.addEventListener('click', () => actions.onRename(entry));

    const deleteBtn = document.createElement('button');
    deleteBtn.type = 'button';
    deleteBtn.className = 'hop-drive-mini-btn is-danger';
    deleteBtn.textContent = t('hop.drive.deleteItemBtn');
    deleteBtn.addEventListener('click', () => actions.onDelete(entry));

    rowActions.append(renameBtn, deleteBtn);
  }

  row.append(mainBtn, rowActions);
  return row;
}
