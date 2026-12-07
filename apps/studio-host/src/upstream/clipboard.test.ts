import { afterEach, describe, expect, it, vi } from 'vitest';

const { writeUpstreamTextHtmlToClipboard, upstreamOnPaste, writeClipboardOnAndroid, readClipboardOnAndroid } = vi.hoisted(() => ({
  writeUpstreamTextHtmlToClipboard: vi.fn(),
  upstreamOnPaste: vi.fn(),
  writeClipboardOnAndroid: vi.fn(() => false),
  readClipboardOnAndroid: vi.fn(() => null as { text: string; html: string } | null),
}));

vi.mock('@upstream/engine/input-handler-keyboard', () => ({
  onPaste: upstreamOnPaste,
  prepareRhwpInternalClipboardHtml: vi.fn(),
  writeTextHtmlToClipboard: writeUpstreamTextHtmlToClipboard,
}));

vi.mock('../core/android-bridge', () => ({
  writeClipboardOnAndroid,
  readClipboardOnAndroid,
}));

import { pasteDataWithUpstreamHandler, readClipboardData, writeTextHtmlToClipboard } from './clipboard';

describe('writeTextHtmlToClipboard', () => {
  afterEach(() => {
    vi.clearAllMocks();
    vi.unstubAllGlobals();
    writeClipboardOnAndroid.mockReturnValue(false);
    readClipboardOnAndroid.mockReturnValue(null);
  });

  it('preserves the upstream rich clipboard write when it succeeds', async () => {
    const writeText = vi.fn();
    vi.stubGlobal('navigator', { clipboard: { writeText } });
    writeUpstreamTextHtmlToClipboard.mockResolvedValue(undefined);

    await writeTextHtmlToClipboard('plain', '<b>rich</b>');

    expect(writeUpstreamTextHtmlToClipboard).toHaveBeenCalledWith('plain', '<b>rich</b>');
    expect(writeText).not.toHaveBeenCalled();
  });

  it('writes via Android native clipboard bridge even when WebView clipboard APIs fail', async () => {
    writeClipboardOnAndroid.mockReturnValue(true);
    writeUpstreamTextHtmlToClipboard.mockRejectedValue(new Error('webview denied'));

    await expect(writeTextHtmlToClipboard('plain', '<b>rich</b>')).resolves.toBeUndefined();
    expect(writeClipboardOnAndroid).toHaveBeenCalledWith('plain', '<b>rich</b>');
  });

  it('stops after a successful native write so the WebView cannot overwrite the rich clip', async () => {
    writeClipboardOnAndroid.mockReturnValue(true);
    const writeText = vi.fn().mockResolvedValue(undefined);
    vi.stubGlobal('navigator', { clipboard: { writeText } });

    await writeTextHtmlToClipboard('plain', '<b>rich</b>');
    expect(writeUpstreamTextHtmlToClipboard).not.toHaveBeenCalled();
    expect(writeText).not.toHaveBeenCalled();
  });

  it('falls back to plain text when a WebView rejects the rich clipboard write', async () => {
    const writeText = vi.fn().mockResolvedValue(undefined);
    vi.stubGlobal('navigator', { clipboard: { writeText } });
    writeUpstreamTextHtmlToClipboard.mockRejectedValue(new Error('rich clipboard unsupported'));

    await writeTextHtmlToClipboard('plain', '<b>rich</b>');

    expect(writeText).toHaveBeenCalledWith('plain');
  });

  it('preserves the original error when plain-text clipboard writes are unavailable', async () => {
    const error = new Error('clipboard denied');
    vi.stubGlobal('navigator', { clipboard: {} });
    writeUpstreamTextHtmlToClipboard.mockRejectedValue(error);

    await expect(writeTextHtmlToClipboard('plain', '<b>rich</b>')).rejects.toBe(error);
  });

  it('reports a failed plain-text fallback to keep cut operations non-destructive', async () => {
    const fallbackError = new Error('plain clipboard denied');
    vi.stubGlobal('navigator', {
      clipboard: { writeText: vi.fn().mockRejectedValue(fallbackError) },
    });
    writeUpstreamTextHtmlToClipboard.mockRejectedValue(new Error('rich clipboard unsupported'));

    await expect(writeTextHtmlToClipboard('plain', '<b>rich</b>')).rejects.toBe(fallbackError);
  });

  it('reads from Android native clipboard first when non-empty', async () => {
    readClipboardOnAndroid.mockReturnValue({ text: '안드로이드', html: '<b>안드로이드</b>' });
    await expect(readClipboardData()).resolves.toEqual({ text: '안드로이드', html: '<b>안드로이드</b>' });
  });

  it('falls through to clipboard.readText when clipboard.read rejects', async () => {
    vi.stubGlobal('navigator', {
      clipboard: {
        read: vi.fn().mockRejectedValue(new Error('Clipboard.read blocked')),
        readText: vi.fn().mockResolvedValue('폴백 텍스트'),
      },
    });
    await expect(readClipboardData()).resolves.toEqual({ text: '폴백 텍스트', html: '' });
  });

  it('routes internal-only paste and external HTML paste via pasteDataWithUpstreamHandler', () => {
    const ih = {
      active: false,
      wasm: {
        pageCount: 1,
        hasInternalClipboard: vi.fn(() => true),
        getClipboardText: vi.fn(() => '내부 텍스트'),
      },
    };
    expect(pasteDataWithUpstreamHandler(ih, { text: '', html: '' })).toBe(true);
    expect(ih.active).toBe(true);
    expect(upstreamOnPaste).toHaveBeenCalledTimes(1);
    expect(upstreamOnPaste.mock.calls[0][0].clipboardData).toBeNull();

    expect(pasteDataWithUpstreamHandler(ih, { text: '외부', html: '<b>외부</b>' })).toBe(true);
    const secondEvent = upstreamOnPaste.mock.calls[1][0];
    expect(secondEvent.clipboardData.getData('text/html')).toBe('<b>외부</b>');
    expect(secondEvent.clipboardData.getData('text/plain')).toBe('외부');

    expect(pasteDataWithUpstreamHandler({ wasm: { pageCount: 0 } }, { text: 'x', html: '' })).toBe(false);
  });
});
