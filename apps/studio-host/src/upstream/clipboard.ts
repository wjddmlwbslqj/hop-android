import {
  onPaste as upstreamOnPaste,
  prepareRhwpInternalClipboardHtml,
  writeTextHtmlToClipboard as writeUpstreamTextHtmlToClipboard,
} from '@upstream/engine/input-handler-keyboard';
import {
  readClipboardOnAndroid,
  writeClipboardOnAndroid,
} from '../core/android-bridge';

export { prepareRhwpInternalClipboardHtml };

export interface ClipboardReadResult {
  text: string;
  html: string;
}

function copyViaHiddenTextarea(text: string, html: string): boolean {
  if (typeof document === 'undefined' || typeof document.execCommand !== 'function' || !document.body) {
    return false;
  }
  const textarea = document.createElement('textarea');
  textarea.value = text;
  textarea.setAttribute('readonly', 'true');
  textarea.style.position = 'fixed';
  textarea.style.left = '-9999px';
  textarea.style.top = '0';
  textarea.style.opacity = '0';
  document.body.appendChild(textarea);

  const onCopy = (event: ClipboardEvent) => {
    if (!event.clipboardData) return;
    event.preventDefault();
    event.clipboardData.setData('text/plain', text);
    if (html) event.clipboardData.setData('text/html', html);
  };
  document.addEventListener('copy', onCopy, true);
  try {
    textarea.focus();
    textarea.select();
    textarea.setSelectionRange(0, textarea.value.length);
    return document.execCommand('copy');
  } catch {
    return false;
  } finally {
    document.removeEventListener('copy', onCopy, true);
    textarea.remove();
  }
}

export async function writeTextHtmlToClipboard(text: string, html: string): Promise<void> {
  // The native Android clip already holds text and HTML. Writing through the WebView clipboard as
  // well could replace it with plain text (no ClipboardItem) and would delay cut's delete.
  if (writeClipboardOnAndroid(text, html)) return;
  try {
    await writeUpstreamTextHtmlToClipboard(text, html);
  } catch (richClipboardError) {
    const clipboard = globalThis.navigator?.clipboard;
    const writeText = clipboard?.writeText;
    if (writeText) {
      try {
        await writeText.call(clipboard, text);
        return;
      } catch (plainClipboardError) {
        if (copyViaHiddenTextarea(text, html)) return;
        throw plainClipboardError;
      }
    }
    if (copyViaHiddenTextarea(text, html)) return;
    throw richClipboardError;
  }
}

export async function readClipboardData(): Promise<ClipboardReadResult> {
  const nativeData = readClipboardOnAndroid();
  if (nativeData && (nativeData.text || nativeData.html)) {
    return nativeData;
  }
  const clipboard = globalThis.navigator?.clipboard;
  if (clipboard?.read) {
    try {
      const items = await clipboard.read();
      for (const item of items) {
        let html = '';
        let text = '';
        if (item.types.includes('text/html')) {
          html = await (await item.getType('text/html')).text();
        }
        if (item.types.includes('text/plain')) {
          text = await (await item.getType('text/plain')).text();
        }
        if (text || html) return { text, html };
      }
    } catch {
      void 0;
    }
  }
  if (clipboard?.readText) {
    try {
      return { text: await clipboard.readText(), html: '' };
    } catch {
      return nativeData ?? { text: '', html: '' };
    }
  }
  return nativeData ?? { text: '', html: '' };
}

export function pasteDataWithUpstreamHandler(
  inputHandler: unknown,
  data: ClipboardReadResult,
): boolean {
  const ih = inputHandler as {
    active?: boolean;
    wasm?: {
      pageCount?: number;
      hasInternalClipboard?: () => boolean;
      getClipboardText?: () => string;
    };
  } | null;
  const wasm = ih?.wasm;
  if (!wasm || (wasm.pageCount ?? 0) <= 0) return false;
  ih.active = true;

  const hasInternal = wasm.hasInternalClipboard?.() === true;
  const internalText = wasm.getClipboardText?.() || '';
  const shouldUseInternalNull =
    hasInternal &&
    ((!data.text && !data.html) ||
      (!data.html && !!data.text && data.text === internalText));

  const clipboardData = shouldUseInternalNull
    ? null
    : {
        getData: (type: string) => {
          if (type === 'text/html') return data.html;
          if (type === 'text/plain') return data.text;
          return '';
        },
        items: [],
      };

  upstreamOnPaste.call(inputHandler, {
    preventDefault() {},
    clipboardData: clipboardData as unknown as DataTransfer | null,
  } as unknown as ClipboardEvent);
  return true;
}
