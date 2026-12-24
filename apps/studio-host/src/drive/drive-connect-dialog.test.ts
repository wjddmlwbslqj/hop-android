import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

const { openExternalUrlMock, subscribeAndroidCbMock, takePendingAndroidCbMock, detectPlatformMock } =
  vi.hoisted(() => ({
    openExternalUrlMock: vi.fn(() => true),
    subscribeAndroidCbMock: vi.fn(() => () => undefined),
    takePendingAndroidCbMock: vi.fn(() => null),
    detectPlatformMock: vi.fn(() => 'android' as const),
  }));

vi.mock('../core/android-bridge', () => ({
  openExternalUrlOnAndroid: openExternalUrlMock,
  subscribeAndroidOAuthCallback: subscribeAndroidCbMock,
  takePendingAndroidOAuthCallback: takePendingAndroidCbMock,
}));

vi.mock('../core/platform', () => ({
  detectDesktopPlatform: detectPlatformMock,
}));

import type { DriveClient } from './drive-client';
import { openDriveConnectDialog } from './drive-connect-dialog';

class FakeElement {
  id = '';
  className = '';
  textContent: string | null = '';
  hidden = false;
  disabled = false;
  type = '';
  value = '';
  placeholder = '';
  tabIndex = 0;
  children: FakeElement[] = [];
  parentNode: FakeElement | null = null;
  tagName: string;
  classList = {
    toggle: (_name: string, _force?: boolean) => false,
  };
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
    return child;
  }
  append(...nodes: FakeElement[]): void {
    for (const node of nodes) this.appendChild(node);
  }
  remove(): void {
    if (!this.parentNode) return;
    this.parentNode.children = this.parentNode.children.filter((c) => c !== this);
    this.parentNode = null;
  }
  focus(): void {}
  addEventListener(type: string, fn: (ev: unknown) => void): void {
    const list = this.listeners.get(type) ?? [];
    list.push(fn);
    this.listeners.set(type, list);
  }
  click(): void {
    for (const fn of this.listeners.get('click') ?? []) {
      fn({ type: 'click', target: this, preventDefault: vi.fn(), stopPropagation: vi.fn() });
    }
  }
  findAll(predicate: (el: FakeElement) => boolean, out: FakeElement[] = []): FakeElement[] {
    if (predicate(this)) out.push(this);
    for (const child of this.children) child.findAll(predicate, out);
    return out;
  }
}

class FakeDocument {
  body = new FakeElement('body');
  hidden = false;
  private listeners = new Map<string, Array<() => void>>();
  createElement(tag: string): FakeElement {
    return new FakeElement(tag);
  }
  getElementById(id: string): FakeElement | null {
    return this.body.findAll((el) => el.id === id)[0] ?? null;
  }
  addEventListener(type: string, fn: () => void): void {
    const list = this.listeners.get(type) ?? [];
    list.push(fn);
    this.listeners.set(type, list);
  }
  removeEventListener(type: string, fn: () => void): void {
    const list = this.listeners.get(type);
    if (!list) return;
    this.listeners.set(type, list.filter((item) => item !== fn));
  }
  dispatchEvent(type: string): void {
    for (const fn of this.listeners.get(type) ?? []) fn();
  }
}

class FakeWindow {
  private listeners = new Map<string, Array<() => void>>();
  intervalCallback: (() => void) | null = null;
  addEventListener(type: string, fn: () => void): void {
    const list = this.listeners.get(type) ?? [];
    list.push(fn);
    this.listeners.set(type, list);
  }
  removeEventListener(type: string, fn: () => void): void {
    const list = this.listeners.get(type);
    if (!list) return;
    this.listeners.set(type, list.filter((item) => item !== fn));
  }
  setInterval(fn: () => void): number {
    this.intervalCallback = fn;
    return 1;
  }
  clearInterval(): void {
    this.intervalCallback = null;
  }
}

const flush = () => new Promise((r) => setTimeout(r, 0));

describe('drive-connect-dialog Android OAuth redirect policy', () => {
  let fakeDoc: FakeDocument;
  let fakeWin: FakeWindow;
  const origDoc = globalThis.document;
  const origWin = globalThis.window;

  beforeEach(() => {
    fakeDoc = new FakeDocument();
    fakeWin = new FakeWindow();
    (globalThis as Record<string, unknown>).document = fakeDoc;
    (globalThis as Record<string, unknown>).window = fakeWin;
    openExternalUrlMock.mockClear();
    subscribeAndroidCbMock.mockClear();
    detectPlatformMock.mockReturnValue('android');
  });

  afterEach(() => {
    (globalThis as Record<string, unknown>).document = origDoc;
    (globalThis as Record<string, unknown>).window = origWin;
  });

  function makeClient(): DriveClient {
    return {
      isAvailable: () => true,
      listMounts: vi.fn(async () => []),
      addMount: vi.fn(),
      removeMount: vi.fn(async () => true),
      testMount: vi.fn(),
      startOAuth: vi.fn(async (req) => ({
        sessionId: `sess-${req.kind}`,
        authUrl: `https://auth.example/${req.kind}`,
        redirectUri: req.useCustomScheme
          ? 'net.golbin.hop://oauth/callback'
          : 'http://127.0.0.1:4567/oauth/callback',
      })),
      pollOAuth: vi.fn(async () => ({ status: 'pending' as const })),
      completeOAuthUrl: vi.fn(),
      cancelOAuth: vi.fn(async () => undefined),
      listEntries: vi.fn(),
      readFile: vi.fn(),
      writeFile: vi.fn(),
      createFolder: vi.fn(),
      renameEntry: vi.fn(),
      deleteEntry: vi.fn(),
    };
  }

  it('uses loopback redirect (useCustomScheme: false) for Google Drive on Android and opens external browser', async () => {
    const client = makeClient();
    const promise = openDriveConnectDialog(client);

    const startBtn = fakeDoc.body.findAll((el) => el.className === 'hop-drive-inline-actions')[0].children[0];
    startBtn.click();
    await flush();

    expect(client.startOAuth).toHaveBeenCalledWith(
      expect.objectContaining({ kind: 'google-drive', useCustomScheme: false }),
    );
    expect(openExternalUrlMock).toHaveBeenCalledWith('https://auth.example/google-drive', false);
    expect(subscribeAndroidCbMock).not.toHaveBeenCalled();

    const closeBtn = fakeDoc.body.findAll((el) => el.className === 'hop-drive-icon-btn')[0];
    closeBtn.click();
    await expect(promise).resolves.toBeNull();
  });

  it('keeps custom scheme for OneDrive on Android and subscribes to callback intent', async () => {
    const client = makeClient();
    const promise = openDriveConnectDialog(client);

    const tabs = fakeDoc.body.findAll((el) => el.className === 'hop-drive-tab');
    tabs[1].click(); // OneDrive
    const startBtn = fakeDoc.body.findAll((el) => el.className === 'hop-drive-inline-actions')[0].children[0];
    startBtn.click();
    await flush();

    expect(client.startOAuth).toHaveBeenCalledWith(
      expect.objectContaining({ kind: 'onedrive', useCustomScheme: true }),
    );
    expect(openExternalUrlMock).toHaveBeenCalledWith('https://auth.example/onedrive', false);
    expect(subscribeAndroidCbMock).toHaveBeenCalledTimes(1);

    const closeBtn = fakeDoc.body.findAll((el) => el.className === 'hop-drive-icon-btn')[0];
    closeBtn.click();
    await expect(promise).resolves.toBeNull();
  });

  it('defers loopback codeReceived token exchange until document is visible on Android', async () => {
    const client = makeClient();
    const mount = {
      id: 'mount-1',
      kind: 'google-drive' as const,
      name: 'Google Drive',
      connected: true,
      hasRefreshToken: true,
      createdAt: '2026-12-24T00:00:00Z',
    };
    const callbackUrl = 'http://127.0.0.1:4567/oauth/callback?code=abc&state=s1';
    client.pollOAuth = vi.fn(async () => ({ status: 'codeReceived' as const, callbackUrl }));
    client.completeOAuthUrl = vi.fn(async () => mount);

    const promise = openDriveConnectDialog(client);
    const startBtn = fakeDoc.body.findAll((el) => el.className === 'hop-drive-inline-actions')[0].children[0];
    startBtn.click();
    await flush();

    fakeDoc.hidden = true;
    fakeWin.intervalCallback?.();
    await flush();
    expect(client.pollOAuth).toHaveBeenCalledWith('sess-google-drive');
    expect(client.completeOAuthUrl).not.toHaveBeenCalled();

    fakeDoc.hidden = false;
    fakeDoc.dispatchEvent('visibilitychange');
    await new Promise((r) => setTimeout(r, 320));

    expect(client.completeOAuthUrl).toHaveBeenCalledTimes(1);
    expect(client.completeOAuthUrl).toHaveBeenCalledWith('sess-google-drive', callbackUrl);
    await expect(promise).resolves.toEqual(mount);
  });
});
