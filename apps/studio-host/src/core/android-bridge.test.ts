import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { hydrateDesktopPlatform, resetDesktopPlatformOverride } from './platform';
import {
  cacheContentUriSyncOnAndroid,
  canShowAndroidTextActions,
  hideAndroidTextActions,
  showAndroidTextActions,
  subscribeAndroidTextAction,
  cacheRecentDocumentAsyncOnAndroid,
  installAndroidExternalLinkInterceptor,
  openExternalUrlOnAndroid,
  pickDocumentOnAndroid,
  printWebViewOnAndroid,
  readClipboardOnAndroid,
  resolveAndroidDisplayName,
  subscribeAndroidOpenIntent,
  takePendingAndroidOpenIntents,
  writeClipboardOnAndroid,
} from './android-bridge';

describe('android-bridge', () => {
  beforeEach(async () => {
    resetDesktopPlatformOverride();
    await hydrateDesktopPlatform(async () => 'android');
    delete (globalThis as { window?: unknown }).window;
    delete (globalThis as { document?: unknown }).document;
  });

  afterEach(() => {
    resetDesktopPlatformOverride();
    delete (globalThis as { window?: unknown }).window;
    delete (globalThis as { document?: unknown }).document;
  });

  it('parses pending incoming open intents from native Android bridge', () => {
    (globalThis as { window?: unknown }).window = {
      __HOP_ANDROID__: {
        takePendingIntentsJson: () =>
          JSON.stringify([
            { uri: 'content://docs/1', fileName: 'report.hwp' },
            { uri: '  ' },
          ]),
      },
    };

    expect(takePendingAndroidOpenIntents()).toEqual([
      { uri: 'content://docs/1', fileName: 'report.hwp' },
    ]);
  });

  it('subscribes to warm hop-android-open-uri events cleanly', () => {
    const listeners = new Map<string, Array<(event: Event) => void>>();
    (globalThis as { window?: unknown }).window = {
      addEventListener: (type: string, fn: (event: Event) => void) => {
        const list = listeners.get(type) ?? [];
        list.push(fn);
        listeners.set(type, list);
      },
      removeEventListener: (type: string, fn: (event: Event) => void) => {
        listeners.set(
          type,
          (listeners.get(type) ?? []).filter((item) => item !== fn),
        );
      },
    };

    const received: Array<{ uri: string; fileName?: string }> = [];
    const unsubscribe = subscribeAndroidOpenIntent((intent) => received.push(intent));

    const event = {
      detail: { uri: 'content://docs/2', fileName: 'shared.hwpx' },
    } as unknown as Event;
    listeners.get('hop-android-open-uri')?.forEach((fn) => fn(event));
    unsubscribe();
    listeners.get('hop-android-open-uri')?.forEach((fn) => fn(event));

    expect(received).toEqual([{ uri: 'content://docs/2', fileName: 'shared.hwpx' }]);
  });

  it('resolves display names and restricts external URL opening to safe protocols', () => {
    const openExternalUrl = vi.fn(() => true);
    const printWebView = vi.fn(() => true);
    (globalThis as { window?: unknown }).window = {
      __HOP_ANDROID__: {
        getDisplayName: (uri: string) => (uri === 'content://docs/3' ? '공문서.hwp' : ''),
        openExternalUrl,
        printWebView,
      },
    };

    expect(resolveAndroidDisplayName('content://docs/3')).toBe('공문서.hwp');
    expect(resolveAndroidDisplayName('content://docs/unknown')).toBeNull();
    expect(openExternalUrlOnAndroid('https://example.com', true)).toBe(true);
    expect(openExternalUrlOnAndroid('javascript:alert(1)', true)).toBe(false);
    expect(openExternalUrl).toHaveBeenCalledTimes(1);
    expect(printWebViewOnAndroid('공문서.hwp')).toBe(true);
    expect(printWebView).toHaveBeenCalledWith('공문서.hwp');
  });

  it('intercepts upstream window.open(about:blank) + location.replace link flow on Android', () => {
    const openExternalUrl = vi.fn(() => true);
    const fallbackOpen = vi.fn();
    (globalThis as { window?: unknown }).window = {
      open: fallbackOpen,
      __HOP_ANDROID__: { openExternalUrl },
    };

    const uninstall = installAndroidExternalLinkInterceptor();
    const opened = window.open('about:blank', '_blank');
    expect(opened).not.toBeNull();
    opened!.opener = null;
    opened!.location.replace('https://hop.example/guide');

    expect(openExternalUrl).toHaveBeenCalledWith('https://hop.example/guide', true);
    expect(fallbackOpen).not.toHaveBeenCalled();

    uninstall();
    expect(window.open).toBe(fallbackOpen);
  });

  it('blocks disallowed schemes in intercepted window.open without calling original open', () => {
    const openExternalUrl = vi.fn(() => true);
    const fallbackOpen = vi.fn();
    (globalThis as { window?: unknown }).window = {
      open: fallbackOpen,
      __HOP_ANDROID__: { openExternalUrl },
    };

    const uninstall = installAndroidExternalLinkInterceptor();
    expect(window.open('file:///etc/passwd', '_blank')).toBeNull();
    expect(window.open('javascript:alert(1)', '_blank')).toBeNull();
    expect(window.open('data:text/plain,hi', '_blank')).toBeNull();
    expect(openExternalUrl).not.toHaveBeenCalled();
    expect(fallbackOpen).not.toHaveBeenCalled();

    uninstall();
  });

  it('picks documents through __HOP_ANDROID__.openDocumentPicker event roundtrip', async () => {
    const listeners = new Map<string, Set<(event: Event) => void>>();
    const dispatch = (name: string, detail: unknown) => {
      for (const listener of listeners.get(name) ?? []) {
        listener({ detail } as unknown as Event);
      }
    };
    const openDocumentPicker = vi.fn(() => {
      queueMicrotask(() => {
        dispatch('hop-android-picker-result', {
          cancelled: false,
          uri: 'content://docs/picked-1',
          fileName: '선택문서.hwp',
        });
      });
      return true;
    });
    (globalThis as { window?: unknown }).window = {
      addEventListener: (name: string, fn: (event: Event) => void) => {
        const set = listeners.get(name) ?? new Set();
        set.add(fn);
        listeners.set(name, set);
      },
      removeEventListener: (name: string, fn: (event: Event) => void) => {
        listeners.get(name)?.delete(fn);
      },
      __HOP_ANDROID__: { openDocumentPicker },
    };

    await expect(pickDocumentOnAndroid()).resolves.toEqual({
      status: 'picked',
      intent: { uri: 'content://docs/picked-1', fileName: '선택문서.hwp' },
    });
    expect(listeners.get('hop-android-picker-result')?.size ?? 0).toBe(0);

    openDocumentPicker.mockImplementationOnce(() => {
      queueMicrotask(() => {
        dispatch('hop-android-picker-result', { cancelled: true });
      });
      return true;
    });
    await expect(pickDocumentOnAndroid()).resolves.toEqual({ status: 'cancelled' });

    openDocumentPicker.mockImplementationOnce(() => false);
    await expect(pickDocumentOnAndroid()).resolves.toEqual({ status: 'unavailable' });
  });

  it('returns Android recent document cache paths and handles unavailable native methods', () => {
    const cacheRecentDocumentAsync = vi.fn(() => ' /data/data/pkg/recent-cache/a.hwp ');
    const cacheContentUriSync = vi.fn(() => '/data/data/pkg/recent-cache/b.hwpx');
    (globalThis as { window?: unknown }).window = {
      __HOP_ANDROID__: { cacheRecentDocumentAsync, cacheContentUriSync },
    };

    expect(cacheRecentDocumentAsyncOnAndroid('content://docs/1', 'a.hwp')).toBe(
      '/data/data/pkg/recent-cache/a.hwp',
    );
    expect(cacheContentUriSyncOnAndroid('content://docs/2', 'b.hwpx')).toBe(
      '/data/data/pkg/recent-cache/b.hwpx',
    );

    (globalThis as { window?: unknown }).window = { __HOP_ANDROID__: {} };
    expect(cacheRecentDocumentAsyncOnAndroid('content://docs/1', 'a.hwp')).toBeNull();
    expect(cacheContentUriSyncOnAndroid('content://docs/2', 'b.hwpx')).toBeNull();
  });

  it('writes and reads clipboard text and html through __HOP_ANDROID__', () => {
    const writeClipboard = vi.fn(() => true);
    const readClipboardJson = vi.fn(() => JSON.stringify({ text: '안녕', html: '<p>안녕</p>' }));
    (globalThis as { window?: unknown }).window = {
      __HOP_ANDROID__: { writeClipboard, readClipboardJson },
    };

    expect(writeClipboardOnAndroid('안녕', '<p>안녕</p>')).toBe(true);
    expect(writeClipboard).toHaveBeenCalledWith('안녕', '<p>안녕</p>');
    expect(readClipboardOnAndroid()).toEqual({ text: '안녕', html: '<p>안녕</p>' });

    readClipboardJson.mockImplementationOnce(() => '{bad-json');
    expect(readClipboardOnAndroid()).toBeNull();

    (globalThis as { window?: unknown }).window = { __HOP_ANDROID__: {} };
    expect(writeClipboardOnAndroid('plain')).toBe(false);
    expect(readClipboardOnAndroid()).toBeNull();
  });

  it('shows and hides the native text action bar through __HOP_ANDROID__', () => {
    const showTextActions = vi.fn(() => true);
    const hideTextActions = vi.fn(() => true);
    (globalThis as { window?: unknown }).window = {
      __HOP_ANDROID__: { showTextActions, hideTextActions },
    };

    expect(canShowAndroidTextActions()).toBe(true);
    expect(showAndroidTextActions({ left: 10.4, top: 20.6, right: 30, bottom: 40 }, true)).toBe(true);
    expect(showTextActions).toHaveBeenCalledWith('{"left":10,"top":21,"right":30,"bottom":40}', true);
    expect(showAndroidTextActions({ left: Number.NaN, top: 0, right: 1, bottom: 1 }, false)).toBe(false);
    expect(showTextActions).toHaveBeenCalledTimes(1);
    expect(hideAndroidTextActions()).toBe(true);

    showTextActions.mockImplementationOnce(() => {
      throw new Error('bridge gone');
    });
    expect(showAndroidTextActions({ left: 0, top: 0, right: 1, bottom: 1 }, false)).toBe(false);

    (globalThis as { window?: unknown }).window = { __HOP_ANDROID__: {} };
    expect(canShowAndroidTextActions()).toBe(false);
    expect(showAndroidTextActions({ left: 0, top: 0, right: 1, bottom: 1 }, false)).toBe(false);
    expect(hideAndroidTextActions()).toBe(false);
  });

  it('delivers only known text actions from hop-android-text-action events', () => {
    const listeners = new Map<string, Array<(event: Event) => void>>();
    (globalThis as { window?: unknown }).window = {
      addEventListener: (type: string, fn: (event: Event) => void) => {
        listeners.set(type, [...(listeners.get(type) ?? []), fn]);
      },
      removeEventListener: (type: string, fn: (event: Event) => void) => {
        listeners.set(type, (listeners.get(type) ?? []).filter((item) => item !== fn));
      },
    };
    const received: string[] = [];
    const unsubscribe = subscribeAndroidTextAction((action) => received.push(action));
    const fire = (detail: unknown) =>
      listeners.get('hop-android-text-action')?.forEach((fn) => fn({ detail } as unknown as Event));

    fire({ action: 'copy' });
    fire({ action: 'select-all' });
    fire({ action: 'format-disk' });
    fire(undefined);
    unsubscribe();
    fire({ action: 'paste' });

    expect(received).toEqual(['copy', 'select-all']);
  });
});
