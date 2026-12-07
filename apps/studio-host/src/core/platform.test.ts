import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  detectDesktopPlatform,
  hydrateDesktopPlatform,
  resetDesktopPlatformOverride,
} from './platform';

const { invokeMock } = vi.hoisted(() => ({
  invokeMock: vi.fn(),
}));

vi.mock('@tauri-apps/api/core', () => ({
  invoke: invokeMock,
}));

describe('platform', () => {
  afterEach(() => {
    invokeMock.mockReset();
    delete (globalThis as { navigator?: Navigator }).navigator;
    delete (globalThis as { window?: unknown }).window;
    resetDesktopPlatformOverride();
  });

  it('hydrates and reuses the resolved desktop platform', async () => {
    await expect(hydrateDesktopPlatform(async () => 'macos')).resolves.toBe('macos');
    expect(detectDesktopPlatform({ platform: 'Win32', userAgent: 'Windows NT 10.0' })).toBe('macos');
  });

  it('invokes desktop_platform when __TAURI_INTERNALS__ exists on http protocol', async () => {
    (globalThis as { window?: unknown }).window = {
      __TAURI_INTERNALS__: {},
      location: { protocol: 'http:' },
    };
    invokeMock.mockResolvedValueOnce('android');

    await expect(hydrateDesktopPlatform()).resolves.toBe('android');
    expect(invokeMock).toHaveBeenCalledWith('desktop_platform');
  });

  it('falls back to navigator detection when hydration fails', async () => {
    Object.defineProperty(globalThis, 'navigator', {
      value: { platform: 'Win32', userAgent: 'Windows NT 10.0' },
      configurable: true,
    });

    await expect(hydrateDesktopPlatform(async () => {
      throw new Error('ipc unavailable');
    })).resolves.toBe('windows');
  });
});
