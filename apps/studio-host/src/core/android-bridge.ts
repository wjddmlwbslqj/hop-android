import { detectDesktopPlatform } from './platform';

export interface HopAndroidNativeBridge {
  takePendingIntentsJson?(): string;
  getDisplayName?(uri: string): string;
  openDocumentPicker?(): boolean;
  cacheRecentDocumentAsync?(uri: string, fileName: string): string;
  cacheContentUriSync?(uri: string, fileName: string): string;
  openExternalUrl?(url: string, chooseApp: boolean): boolean;
  shareBase64File?(base64Data: string, fileName: string, mimeType: string, mode: 'view' | 'share'): boolean;
  printWebView?(jobName: string): boolean;
  printWebViewWithOrientation?(jobName: string, landscape: boolean): boolean;
  writeClipboard?(text: string, html: string): boolean;
  readClipboardJson?(): string;
  showTextActions?(rectJson: string, hasSelection: boolean): boolean;
  hideTextActions?(): boolean;
  speakText?(text: string, rate: number): boolean;
  stopSpeaking?(): boolean;
  takePendingOAuthCallbackUrl?(): string;
}

export type AndroidTextAction = 'cut' | 'copy' | 'paste' | 'select-all';

/** Content rect in WebView CSS pixels (visual-viewport scale already applied). */
export interface AndroidContentRect {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

export interface AndroidOpenIntent {
  uri: string;
  fileName?: string;
}

export type AndroidPickedDocumentResult =
  | { status: 'unavailable' }
  | { status: 'cancelled' }
  | { status: 'picked'; intent: AndroidOpenIntent };

type AndroidWindow = Window & {
  __HOP_ANDROID__?: HopAndroidNativeBridge;
};

const ANDROID_OPEN_URI_EVENT = 'hop-android-open-uri';
const ANDROID_OAUTH_CALLBACK_EVENT = 'hop-android-oauth-callback';
const ANDROID_PICKER_RESULT_EVENT = 'hop-android-picker-result';
const ANDROID_TEXT_ACTION_EVENT = 'hop-android-text-action';
const ANDROID_TEXT_ACTIONS = new Set<AndroidTextAction>(['cut', 'copy', 'paste', 'select-all']);
const ALLOWED_EXTERNAL_PROTOCOLS = new Set(['http:', 'https:', 'mailto:']);

function getAndroidWindow(): AndroidWindow | null {
  return typeof window === 'undefined' ? null : (window as AndroidWindow);
}

function getNativeBridge(): HopAndroidNativeBridge | null {
  if (detectDesktopPlatform() !== 'android') return null;
  return getAndroidWindow()?.__HOP_ANDROID__ ?? null;
}

function isAllowedExternalUrl(rawUrl: string): boolean {
  try {
    const parsed = new URL(rawUrl);
    return ALLOWED_EXTERNAL_PROTOCOLS.has(parsed.protocol);
  } catch {
    return false;
  }
}

function encodeBase64(bytes: Uint8Array): string {
  const chunkSize = 0x8000;
  const parts: string[] = [];
  for (let offset = 0; offset < bytes.length; offset += chunkSize) {
    const chunk = bytes.subarray(offset, offset + chunkSize);
    parts.push(String.fromCharCode(...chunk));
  }
  return btoa(parts.join(''));
}

function normalizeIntentItem(raw: unknown): AndroidOpenIntent | null {
  if (!raw || typeof raw !== 'object') return null;
  const candidate = raw as { uri?: unknown; fileName?: unknown };
  if (typeof candidate.uri !== 'string' || !candidate.uri.trim()) return null;
  const fileName =
    typeof candidate.fileName === 'string' && candidate.fileName.trim()
      ? candidate.fileName.trim()
      : undefined;
  return { uri: candidate.uri.trim(), ...(fileName ? { fileName } : {}) };
}

export function takePendingAndroidOpenIntents(): AndroidOpenIntent[] {
  const bridge = getNativeBridge();
  if (!bridge?.takePendingIntentsJson) return [];
  try {
    const rawJson = bridge.takePendingIntentsJson();
    if (!rawJson) return [];
    const parsed = JSON.parse(rawJson);
    if (!Array.isArray(parsed)) return [];
    return parsed
      .map(normalizeIntentItem)
      .filter((item): item is AndroidOpenIntent => item !== null);
  } catch {
    return [];
  }
}

export function subscribeAndroidOpenIntent(
  handler: (intent: AndroidOpenIntent) => void,
): () => void {
  const win = getAndroidWindow();
  if (!win || typeof win.addEventListener !== 'function') return () => {};
  const listener = (event: Event) => {
    const intent = normalizeIntentItem((event as CustomEvent).detail);
    if (intent) handler(intent);
  };
  win.addEventListener(ANDROID_OPEN_URI_EVENT, listener);
  return () => {
    win.removeEventListener?.(ANDROID_OPEN_URI_EVENT, listener);
  };
}

export function resolveAndroidDisplayName(uri: string): string | null {
  const bridge = getNativeBridge();
  if (!bridge?.getDisplayName) return null;
  try {
    const name = bridge.getDisplayName(uri);
    return typeof name === 'string' && name.trim() ? name.trim() : null;
  } catch {
    return null;
  }
}

export async function pickDocumentOnAndroid(): Promise<AndroidPickedDocumentResult> {
  const win = getAndroidWindow();
  const bridge = getNativeBridge();
  if (!win || !bridge?.openDocumentPicker || typeof win.addEventListener !== 'function') {
    return { status: 'unavailable' };
  }

  return new Promise<AndroidPickedDocumentResult>((resolve) => {
    let settled = false;
    const finish = (result: AndroidPickedDocumentResult) => {
      if (settled) return;
      settled = true;
      win.removeEventListener?.(ANDROID_PICKER_RESULT_EVENT, listener);
      resolve(result);
    };
    const listener = (event: Event) => {
      const detail = (event as CustomEvent).detail as
        | { cancelled?: unknown; uri?: unknown; fileName?: unknown }
        | undefined;
      if (!detail || detail.cancelled === true) {
        finish({ status: 'cancelled' });
        return;
      }
      const intent = normalizeIntentItem(detail);
      finish(intent ? { status: 'picked', intent } : { status: 'cancelled' });
    };

    win.addEventListener(ANDROID_PICKER_RESULT_EVENT, listener);
    try {
      const launched = Boolean(bridge.openDocumentPicker?.());
      if (!launched) {
        finish({ status: 'unavailable' });
      }
    } catch {
      finish({ status: 'unavailable' });
    }
  });
}

export function cacheRecentDocumentAsyncOnAndroid(
  uri: string,
  fileName: string,
): string | null {
  const bridge = getNativeBridge();
  if (!bridge?.cacheRecentDocumentAsync) return null;
  try {
    const cachePath = bridge.cacheRecentDocumentAsync(uri, fileName);
    return typeof cachePath === 'string' && cachePath.trim() ? cachePath.trim() : null;
  } catch {
    return null;
  }
}

export function cacheContentUriSyncOnAndroid(
  uri: string,
  fileName: string,
): string | null {
  const bridge = getNativeBridge();
  if (!bridge?.cacheContentUriSync) return null;
  try {
    const cachePath = bridge.cacheContentUriSync(uri, fileName);
    return typeof cachePath === 'string' && cachePath.trim() ? cachePath.trim() : null;
  } catch {
    return null;
  }
}

export function openExternalUrlOnAndroid(url: string, chooseApp = true): boolean {
  if (!isAllowedExternalUrl(url)) return false;
  const bridge = getNativeBridge();
  if (!bridge?.openExternalUrl) return false;
  try {
    return Boolean(bridge.openExternalUrl(url, chooseApp));
  } catch {
    return false;
  }
}

export function printWebViewOnAndroid(jobName: string, landscape = false): boolean {
  const bridge = getNativeBridge();
  try {
    if (bridge?.printWebViewWithOrientation) return Boolean(bridge.printWebViewWithOrientation(jobName, landscape));
    if (!bridge?.printWebView) return false;
    return Boolean(bridge.printWebView(jobName));
  } catch {
    return false;
  }
}

export interface AndroidClipboardPayload {
  text: string;
  html: string;
}

export function writeClipboardOnAndroid(text: string, html = ''): boolean {
  const bridge = getNativeBridge();
  if (!bridge?.writeClipboard) return false;
  try {
    return Boolean(bridge.writeClipboard(text, html));
  } catch {
    return false;
  }
}

export function readClipboardOnAndroid(): AndroidClipboardPayload | null {
  const bridge = getNativeBridge();
  if (!bridge?.readClipboardJson) return null;
  try {
    const raw = bridge.readClipboardJson();
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<AndroidClipboardPayload>;
    return {
      text: typeof parsed.text === 'string' ? parsed.text : '',
      html: typeof parsed.html === 'string' ? parsed.html : '',
    };
  } catch {
    return null;
  }
}

export function openOrShareFileOnAndroid(
  bytes: Uint8Array,
  fileName: string,
  mimeType: string,
  mode: 'view' | 'share' = 'share',
): boolean {
  const bridge = getNativeBridge();
  if (!bridge?.shareBase64File) return false;
  try {
    return Boolean(bridge.shareBase64File(encodeBase64(bytes), fileName, mimeType, mode));
  } catch {
    return false;
  }
}

export function installAndroidExternalLinkInterceptor(): () => void {
  const win = getAndroidWindow();
  const bridge = getNativeBridge();
  if (!win || !bridge?.openExternalUrl) return () => {};

  const originalOpen = win.open;

  win.open = ((url?: string | URL, target?: string, features?: string): Window | null => {
    const rawUrl = url instanceof URL ? url.href : typeof url === 'string' ? url : '';
    if (rawUrl && isAllowedExternalUrl(rawUrl)) {
      openExternalUrlOnAndroid(rawUrl, true);
      return null;
    }
    if (rawUrl === '' || rawUrl === 'about:blank') {
      const delegateExternalUrl = (href: string) => {
        if (isAllowedExternalUrl(href)) {
          openExternalUrlOnAndroid(href, true);
        }
      };
      return {
        opener: null,
        closed: false,
        close: () => undefined,
        focus: () => undefined,
        location: {
          replace: delegateExternalUrl,
          assign: delegateExternalUrl,
        },
      } as unknown as Window;
    }
    return null;
  }) as typeof win.open;

  const handleAnchorClick = (event: MouseEvent) => {
    const target = event.target as Element | null;
    const anchor = target?.closest?.('a[href]') as HTMLAnchorElement | null;
    if (!anchor) return;
    const href = anchor.getAttribute('href') ?? '';
    const resolved = anchor.href || href;
    if (!isAllowedExternalUrl(resolved)) return;
    event.preventDefault();
    openExternalUrlOnAndroid(resolved, true);
  };

  if (typeof document !== 'undefined') {
    document.addEventListener('click', handleAnchorClick, true);
  }

  return () => {
    win.open = originalOpen;
    if (typeof document !== 'undefined') {
      document.removeEventListener('click', handleAnchorClick, true);
    }
  };
}

export function canShowAndroidTextActions(): boolean {
  return typeof getNativeBridge()?.showTextActions === 'function';
}

/** Shows the native floating Cut/Copy/Paste/Select all bar next to a content rect. */
export function showAndroidTextActions(rect: AndroidContentRect, hasSelection: boolean): boolean {
  const bridge = getNativeBridge();
  if (!bridge?.showTextActions) return false;
  const values = [rect.left, rect.top, rect.right, rect.bottom];
  if (!values.every((value) => Number.isFinite(value))) return false;
  const [left, top, right, bottom] = values.map((value) => Math.round(value));
  try {
    return Boolean(bridge.showTextActions(JSON.stringify({ left, top, right, bottom }), hasSelection));
  } catch {
    return false;
  }
}

export function hideAndroidTextActions(): boolean {
  const bridge = getNativeBridge();
  if (!bridge?.hideTextActions) return false;
  try {
    return Boolean(bridge.hideTextActions());
  } catch {
    return false;
  }
}

const ANDROID_TTS_DONE_EVENT = 'hop-android-tts-done';

export function speakTextOnAndroid(text: string, rate = 1.0): boolean {
  const bridge = getNativeBridge();
  if (!bridge?.speakText) return false;
  try {
    return Boolean(bridge.speakText(text, rate));
  } catch {
    return false;
  }
}

export function stopSpeakingOnAndroid(): boolean {
  const bridge = getNativeBridge();
  if (!bridge?.stopSpeaking) return false;
  try {
    return Boolean(bridge.stopSpeaking());
  } catch {
    return false;
  }
}

export function subscribeAndroidTtsDone(handler: () => void): () => void {
  const win = getAndroidWindow();
  if (!win || typeof win.addEventListener !== 'function') return () => {};
  const listener = () => handler();
  win.addEventListener(ANDROID_TTS_DONE_EVENT, listener);
  return () => {
    win.removeEventListener?.(ANDROID_TTS_DONE_EVENT, listener);
  };
}

/** Menu clicks on the native bar arrive as `hop-android-text-action` window events. */
export function subscribeAndroidTextAction(
  handler: (action: AndroidTextAction) => void,
): () => void {
  const win = getAndroidWindow();
  if (!win || typeof win.addEventListener !== 'function') return () => {};
  const listener = (event: Event) => {
    const action = ((event as CustomEvent).detail as { action?: unknown } | undefined)?.action;
    if (typeof action === 'string' && ANDROID_TEXT_ACTIONS.has(action as AndroidTextAction)) {
      handler(action as AndroidTextAction);
    }
  };
  win.addEventListener(ANDROID_TEXT_ACTION_EVENT, listener);
  return () => {
    win.removeEventListener?.(ANDROID_TEXT_ACTION_EVENT, listener);
  };
}

export function takePendingAndroidOAuthCallback(): string | null {
  const bridge = getNativeBridge();
  if (!bridge?.takePendingOAuthCallbackUrl) return null;
  try {
    const raw = bridge.takePendingOAuthCallbackUrl();
    return typeof raw === 'string' && raw.trim() ? raw.trim() : null;
  } catch {
    return null;
  }
}

export function subscribeAndroidOAuthCallback(handler: (url: string) => void): () => void {
  const win = getAndroidWindow();
  if (!win || typeof win.addEventListener !== 'function') return () => {};
  const listener = (event: Event) => {
    const url = ((event as CustomEvent).detail as { url?: unknown } | undefined)?.url;
    if (typeof url === 'string' && url.trim()) {
      handler(url.trim());
    }
  };
  win.addEventListener(ANDROID_OAUTH_CALLBACK_EVENT, listener);
  return () => {
    win.removeEventListener?.(ANDROID_OAUTH_CALLBACK_EVENT, listener);
  };
}
