import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { hydrateDesktopPlatform, resetDesktopPlatformOverride } from './platform';
import {
  installAndroidExternalLinkInterceptor,
  openExternalUrlOnAndroid,
  printWebViewOnAndroid,
  resolveAndroidDisplayName,
  subscribeAndroidOpenIntent,
  takePendingAndroidOpenIntents,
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
});
