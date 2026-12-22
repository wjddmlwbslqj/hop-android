import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

const { showConfirmMock, showToastMock, openConnectMock } = vi.hoisted(() => ({
  showConfirmMock: vi.fn(async () => true),
  showToastMock: vi.fn(),
  openConnectMock: vi.fn(async () => null),
}));

vi.mock('@/upstream/ui', () => ({
  showConfirm: showConfirmMock,
  showToast: showToastMock,
}));

vi.mock('./drive-connect-dialog', () => ({
  openDriveConnectDialog: openConnectMock,
}));

import type { DriveClient } from './drive-client';
import { openDriveExplorerModal } from './drive-explorer-modal';
import type { DriveEntry, DriveMountSummary } from './drive-types';

class FakeElement {
  id = '';
  className = '';
  textContent: string | null = '';
  hidden = false;
  disabled = false;
  type = '';
  value = '';
  placeholder = '';
  checked = false;
  selected = false;
  tabIndex = 0;
  children: FakeElement[] = [];
  parentNode: FakeElement | null = null;
  tagName: string;
  private attrs = new Map<string, string>();
  private listeners = new Map<string, Array<(ev: unknown) => void>>();

  constructor(tag = 'div') {
    this.tagName = tag.toUpperCase();
  }

  setAttribute(name: string, val: string): void {
    this.attrs.set(name, val);
  }

  getAttribute(name: string): string | null {
    return this.attrs.get(name) ?? null;
  }

  appendChild(child: FakeElement): FakeElement {
    child.parentNode = this;
    this.children.push(child);
    if (
      this.tagName === 'SELECT' &&
      child.tagName === 'OPTION' &&
      (child.selected || this.children.length === 1)
    ) {
      this.value = child.value;
    }
    return child;
  }

  append(...nodes: FakeElement[]): void {
    for (const node of nodes) this.appendChild(node);
  }

  replaceChildren(...nodes: FakeElement[]): void {
    this.children = [];
    this.append(...nodes);
  }

  remove(): void {
    if (!this.parentNode) return;
    this.parentNode.children = this.parentNode.children.filter((c) => c !== this);
    this.parentNode = null;
  }

  focus(): void {
    (globalThis.document as unknown as FakeDocument).activeElement = this;
  }

  select(): void {}

  addEventListener(type: string, fn: (ev: unknown) => void): void {
    const list = this.listeners.get(type) ?? [];
    list.push(fn);
    this.listeners.set(type, list);
  }

  dispatchEvent(ev: Record<string, unknown>): void {
    const event = { target: this, preventDefault: vi.fn(), stopPropagation: vi.fn(), ...ev };
    for (const fn of this.listeners.get(String(ev.type)) ?? []) fn(event);
  }

  click(): void {
    this.dispatchEvent({ type: 'click' });
  }

  findAll(predicate: (el: FakeElement) => boolean, out: FakeElement[] = []): FakeElement[] {
    if (predicate(this)) out.push(this);
    for (const child of this.children) child.findAll(predicate, out);
    return out;
  }
}

class FakeDocument {
  body = new FakeElement('body');
  activeElement: FakeElement | null = null;
  createElement(tag: string): FakeElement {
    return new FakeElement(tag);
  }
  getElementById(id: string): FakeElement | null {
    return this.body.findAll((el) => el.id === id)[0] ?? null;
  }
}

class FakeWindow {
  private listeners = new Map<string, Array<(ev: unknown) => void>>();
  addEventListener(type: string, fn: (ev: unknown) => void): void {
    const list = this.listeners.get(type) ?? [];
    list.push(fn);
    this.listeners.set(type, list);
  }
  removeEventListener(type: string, fn: (ev: unknown) => void): void {
    this.listeners.set(type, (this.listeners.get(type) ?? []).filter((f) => f !== fn));
  }
  dispatchKey(key: string): void {
    const ev = { type: 'keydown', key, preventDefault: vi.fn(), stopPropagation: vi.fn() };
    for (const fn of [...(this.listeners.get('keydown') ?? [])]) fn(ev);
  }
}

const MOUNT: DriveMountSummary = {
  id: 'm1',
  kind: 'google-drive',
  name: 'Team Drive',
  connected: true,
  hasRefreshToken: true,
  createdAt: '2026-12-15T00:00:00Z',
};

const flush = () => new Promise((r) => setTimeout(r, 0));

describe('drive-explorer-modal', () => {
  let fakeDoc: FakeDocument;
  let fakeWin: FakeWindow;
  const origDoc = globalThis.document;
  const origWin = globalThis.window;

  beforeEach(() => {
    fakeDoc = new FakeDocument();
    fakeWin = new FakeWindow();
    (globalThis as Record<string, unknown>).document = fakeDoc;
    (globalThis as Record<string, unknown>).window = fakeWin;
    showConfirmMock.mockClear();
    showToastMock.mockClear();
  });

  afterEach(() => {
    (globalThis as Record<string, unknown>).document = origDoc;
    (globalThis as Record<string, unknown>).window = origWin;
  });

  function makeClient(entriesByFolder: Record<string, DriveEntry[]>): DriveClient {
    return {
      isAvailable: () => true,
      listMounts: vi.fn(async () => [MOUNT]),
      addMount: vi.fn(),
      removeMount: vi.fn(async () => true),
      testMount: vi.fn(async () => ({ ok: true, message: 'OK' })),
      startOAuth: vi.fn(),
      pollOAuth: vi.fn(),
      completeOAuthUrl: vi.fn(),
      cancelOAuth: vi.fn(),
      listEntries: vi.fn(async (_mountId, folderId = 'root') => ({
        mountId: 'm1',
        folderId,
        folderName: folderId,
        entries: entriesByFolder[folderId] ?? [],
      })),
      readFile: vi.fn(),
      writeFile: vi.fn(),
      createFolder: vi.fn(async (_m, _p, name) => ({
        id: 'new-dir', name, path: `/${name}`, isFolder: true, readOnly: false,
      })),
      renameEntry: vi.fn(async (_m, id, newName) => ({
        id, name: newName, path: `/${newName}`, isFolder: false, readOnly: false,
      })),
      deleteEntry: vi.fn(async () => undefined),
    };
  }

  it('escapes XSS-like filenames via textContent, navigates folders, and manages entries', async () => {
    const client = makeClient({
      root: [
        { id: 'sub-1', name: 'Projects', path: '/Projects', isFolder: true, readOnly: false },
        { id: 'xss-1', name: '<img src=x onerror=alert(1)>.hwpx', path: '/xss.hwpx', isFolder: false, readOnly: false },
      ],
      'sub-1': [
        { id: 'doc-1', name: 'spec.docx', path: '/Projects/spec.docx', isFolder: false, readOnly: false },
      ],
    });

    const modalPromise = openDriveExplorerModal(client, { mode: 'browse' });
    await flush();

    const names = fakeDoc.body.findAll((el) => el.className === 'hop-drive-entry-name').map((el) => el.textContent);
    expect(names).toEqual(['Projects', '<img src=x onerror=alert(1)>.hwpx']);
    expect(fakeDoc.body.findAll((el) => el.tagName === 'IMG')).toHaveLength(0);

    // Enter Projects subfolder then return via root breadcrumb.
    const rows = fakeDoc.body.findAll((el) => el.className.includes('hop-drive-entry-row'));
    rows[0].findAll((el) => el.className === 'hop-drive-entry-main')[0].click();
    await flush();
    expect(client.listEntries).toHaveBeenLastCalledWith('m1', 'sub-1');

    // Create folder inside Projects using prompt modal.
    const toolbarBtns = fakeDoc.body.findAll((el) => el.className.includes('hop-drive-toolbar-actions'))[0].children;
    toolbarBtns[3].click();
    await flush();
    const prompt = fakeDoc.getElementById('hop-drive-prompt-backdrop')!;
    const promptInput = prompt.findAll((el) => el.tagName === 'INPUT')[0];
    promptInput.value = 'Q4 Drafts';
    prompt.findAll((el) => el.className.includes('hop-drive-btn-primary'))[0].click();
    await flush();
    expect(client.createFolder).toHaveBeenCalledWith('m1', 'sub-1', 'Q4 Drafts');

    // Return to root breadcrumb and rename + delete an entry.
    const crumbs = fakeDoc.body.findAll((el) => el.className.includes('hop-drive-crumb'));
    crumbs[0].click();
    await flush();

    const fileActions = fakeDoc.body.findAll((el) => el.className === 'hop-drive-entry-actions')[1].children;
    fileActions[1].click(); // rename
    await flush();
    const renamePrompt = fakeDoc.getElementById('hop-drive-prompt-backdrop')!;
    renamePrompt.findAll((el) => el.tagName === 'INPUT')[0].value = 'safe.hwpx';
    renamePrompt.findAll((el) => el.className.includes('hop-drive-btn-primary'))[0].click();
    await flush();
    expect(client.renameEntry).toHaveBeenCalledWith('m1', 'xss-1', 'safe.hwpx');

    const updatedActions = fakeDoc.body.findAll((el) => el.className === 'hop-drive-entry-actions')[1].children;
    updatedActions[2].click(); // delete
    await flush();
    expect(client.deleteEntry).toHaveBeenCalledWith('m1', 'xss-1');

    fakeWin.dispatchKey('Escape');
    await expect(modalPromise).resolves.toBe(false);
  });

  it('supports save-as mode and resolves true after saving to selected folder', async () => {
    const client = makeClient({ root: [] });
    const onSaveHere = vi.fn(async () => undefined);
    const modalPromise = openDriveExplorerModal(client, {
      mode: 'save-as',
      workspace: 'spreadsheet',
      defaultFileName: 'budget.xlsx',
      defaultFormat: 'xlsx',
      onSaveHere,
    });
    await flush();

    const saveBtn = fakeDoc.body.findAll((el) => el.className.includes('hop-drive-save-bar'))[0].children[2];
    saveBtn.click();
    await expect(modalPromise).resolves.toBe(true);
    expect(onSaveHere).toHaveBeenCalledWith(
      expect.objectContaining({ mount: MOUNT, parentId: 'root', fileName: 'budget.xlsx', format: 'xlsx' }),
    );
  });
});
