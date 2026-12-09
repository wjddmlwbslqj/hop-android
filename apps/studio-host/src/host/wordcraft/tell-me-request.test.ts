import { afterEach, describe, expect, it, vi } from 'vitest';
import { resetDesktopPlatformOverride } from '../../core/platform';
import { TELL_ME_REQUEST_EVENT, isTellMeShortcut, requestTellMe } from './tell-me-request';

type Chord = Parameters<typeof isTellMeShortcut>[0];

const chord = (over: Partial<Chord>): Chord => ({ key: '', code: '', ctrlKey: false, metaKey: false, shiftKey: false, altKey: false, ...over });

function setPlatform(platform: string, userAgent: string): void {
  Object.defineProperty(globalThis, 'navigator', { value: { platform, userAgent }, configurable: true });
  resetDesktopPlatformOverride();
}

afterEach(() => {
  delete (globalThis as { navigator?: Navigator }).navigator;
  resetDesktopPlatformOverride();
});

describe('isTellMeShortcut (the chord a swallowing text field lets through)', () => {
  it('is Ctrl+K and Alt+Q, also on a Korean layout that reports the jamo', () => {
    setPlatform('Win32', 'Windows NT 10.0');
    expect(isTellMeShortcut(chord({ key: 'k', code: 'KeyK', ctrlKey: true }))).toBe(true);
    expect(isTellMeShortcut(chord({ key: 'K', code: 'KeyK', ctrlKey: true }))).toBe(true);
    expect(isTellMeShortcut(chord({ key: 'ㅏ', code: 'KeyK', ctrlKey: true }))).toBe(true);
    expect(isTellMeShortcut(chord({ key: 'q', code: 'KeyQ', altKey: true }))).toBe(true);
    expect(isTellMeShortcut(chord({ key: 'ㅂ', code: 'KeyQ', altKey: true }))).toBe(true);
  });

  it('is Cmd+K on macOS', () => {
    setPlatform('MacIntel', 'Macintosh');
    expect(isTellMeShortcut(chord({ key: 'k', code: 'KeyK', metaKey: true }))).toBe(true);
  });

  it('is nothing else: typing and every other chord stay with the field', () => {
    setPlatform('Win32', 'Windows NT 10.0');
    expect(isTellMeShortcut(chord({ key: 'k', code: 'KeyK' }))).toBe(false);
    expect(isTellMeShortcut(chord({ key: 'q', code: 'KeyQ' }))).toBe(false);
    for (const key of ['z', 'y', 'a', 'c', 'v', 'x', 'b', 'i', 'u', 'f', 'h', 's', 'p']) {
      expect(isTellMeShortcut(chord({ key, code: `Key${key.toUpperCase()}`, ctrlKey: true })), `Ctrl+${key}`).toBe(false);
    }
    expect(isTellMeShortcut(chord({ key: 'Enter', code: 'Enter' }))).toBe(false);
    expect(isTellMeShortcut(chord({ key: 'Escape', code: 'Escape' }))).toBe(false);
  });
});

describe('requestTellMe', () => {
  it('dispatches the request event on the given target', () => {
    const dispatchEvent = vi.fn(() => true);
    class FakeCustomEvent {
      constructor(readonly type: string) {}
    }
    vi.stubGlobal('CustomEvent', FakeCustomEvent);
    try {
      requestTellMe({ dispatchEvent });
    } finally {
      vi.unstubAllGlobals();
    }
    expect(dispatchEvent).toHaveBeenCalledTimes(1);
    expect((dispatchEvent.mock.calls[0] as unknown as [{ type: string }])[0].type).toBe(TELL_ME_REQUEST_EVENT);
  });
});
