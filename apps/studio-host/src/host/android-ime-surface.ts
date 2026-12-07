/**
 * Android native input surface.
 *
 * Replaces the Windows-style hidden 1x1 textarea on Android with a real, caret-positioned
 * textarea that mirrors the paragraph around the caret. Gboard and Samsung Keyboard therefore
 * see real surrounding text: predictions, autocorrect, auto-capitalisation, Hangul composition
 * and space-bar cursor control behave as in native apps. Upstream's textarea stays as a
 * never-focused register (see android-ime-session.ts).
 *
 * Opt out (rollback) with localStorage `hop.android.legacyIme = '1'`.
 */
import { detectDesktopPlatform } from '../core/platform';
import { t } from '../hop-i18n';
import { computeSurfaceBox } from './android-ime-model';
import type { ImeInputHandler, MirrorContext } from './android-ime-document';
import { AndroidImeSession } from './android-ime-session';

export const LEGACY_IME_STORAGE_KEY = 'hop.android.legacyIme';
export const IME_SURFACE_CLASS = 'hop-ime-surface';
const NATIVE_IME_ROOT_CLASS = 'hop-native-ime';
const VIEWPORT_MARGIN_PX = 24;
const REFRESH_EVENTS = [
  'cursor-rect-updated',
  'document-changed',
  'history-jumped',
  'zoom-changed',
  'document-layout-refreshed',
] as const;

export interface ImeEventBus {
  on(event: string, handler: (...args: unknown[]) => void): () => void;
}

export interface AndroidImeController {
  readonly surface: HTMLTextAreaElement;
  focus(): void;
  isComposing(): boolean;
  currentMirror(): MirrorContext | null;
  /** Re-reads the document into the surface now (outside composition). */
  refresh(): void;
  dispose(): void;
}

type StorageLike = Pick<Storage, 'getItem'>;

function defaultStorage(): StorageLike | null {
  try {
    return typeof localStorage === 'undefined' ? null : localStorage;
  } catch {
    return null;
  }
}

export function isAndroidNativeImeEnabled(storage: StorageLike | null = defaultStorage()): boolean {
  if (detectDesktopPlatform() !== 'android') return false;
  try {
    return storage?.getItem(LEGACY_IME_STORAGE_KEY) !== '1';
  } catch {
    return true;
  }
}

function createSurface(doc: Document): HTMLTextAreaElement {
  const surface = doc.createElement('textarea');
  surface.className = `${IME_SURFACE_CLASS} hidden-textarea`;
  surface.rows = 1;
  surface.wrap = 'off';
  surface.spellcheck = true;
  surface.setAttribute('inputmode', 'text');
  surface.setAttribute('enterkeyhint', 'enter');
  surface.setAttribute('autocorrect', 'on');
  surface.setAttribute('autocapitalize', 'sentences');
  surface.setAttribute('aria-label', t('hop.ime.surfaceLabel'));
  return surface;
}

/** Upstream's textarea becomes a value register: never focusable, hidden from assistive tech. */
function neutralizeRegister(register: HTMLTextAreaElement, focusSurface: () => void): () => void {
  register.setAttribute('aria-hidden', 'true');
  register.tabIndex = -1;
  register.inert = true;
  // ~50 upstream call sites focus the register; all of them now focus the surface instead.
  register.focus = () => focusSurface();
  return () => {
    Reflect.deleteProperty(register, 'focus');
    register.inert = false;
    register.removeAttribute('aria-hidden');
  };
}

function positionSurface(surface: HTMLTextAreaElement, ih: ImeInputHandler): void {
  const rect = ih.cursor.getRect();
  if (!rect) return;
  const contentWidth = surface.parentElement?.clientWidth ?? 0;
  const box = computeSurfaceBox(
    rect,
    ih.viewportManager?.getZoom?.() ?? 1,
    ih.virtualScroll?.getPageLeftResolved?.(rect.pageIndex, contentWidth) ?? 0,
    ih.virtualScroll?.getPageOffset?.(rect.pageIndex) ?? 0,
  );
  surface.style.left = `${box.left}px`;
  surface.style.top = `${box.top}px`;
  surface.style.width = `${box.width}px`;
  surface.style.height = `${box.height}px`;
  surface.style.fontSize = `${box.fontSize}px`;
  surface.style.lineHeight = `${box.height}px`;
}

/** Scrolls the editor so the caret stays above the soft keyboard when the viewport shrinks. */
function keepCaretVisible(scroller: HTMLElement, surface: HTMLElement, viewport: VisualViewport): void {
  const rect = surface.getBoundingClientRect();
  const top = viewport.offsetTop + VIEWPORT_MARGIN_PX;
  const bottom = viewport.offsetTop + viewport.height - VIEWPORT_MARGIN_PX;
  if (rect.bottom > bottom) scroller.scrollTop += rect.bottom - bottom;
  else if (rect.top < top) scroller.scrollTop -= top - rect.top;
}

function wireSurfaceEvents(
  surface: HTMLTextAreaElement,
  session: AndroidImeSession,
  ih: ImeInputHandler,
  afterClipboard: () => void,
): void {
  surface.addEventListener('keydown', (event) => session.handleKeyDown(event));
  surface.addEventListener('beforeinput', (event) => session.handleBeforeInput(event as InputEvent));
  surface.addEventListener('input', () => session.handleInput());
  surface.addEventListener('compositionstart', () => session.handleCompositionStart());
  surface.addEventListener('compositionend', () => session.handleCompositionEnd());
  surface.addEventListener('blur', () => {
    session.forceCommit();
    ih.onInputBlurBound();
  });
  surface.addEventListener('copy', (event) => {
    // Upstream fills the clipboard from the document; if it declines, the native copy of the
    // mirrored selection (the same text) is a correct fallback.
    if (ih.onCopyBound(event) === true) event.preventDefault();
  });
  surface.addEventListener('cut', (event) => {
    ih.onCutBound(event);
    event.preventDefault();
    afterClipboard();
  });
  surface.addEventListener('paste', (event) => {
    ih.onPasteBound(event);
    event.preventDefault();
    afterClipboard();
  });
}

export function mountAndroidImeSurface(
  container: HTMLElement,
  ih: ImeInputHandler,
  eventBus: ImeEventBus,
): AndroidImeController | null {
  if (!isAndroidNativeImeEnabled()) return null;
  const doc = container.ownerDocument;
  const win = doc.defaultView;
  const surface = createSurface(doc);
  const session = new AndroidImeSession(ih, surface);
  let frame = 0;

  const ensureAttached = () => {
    // CanvasView empties #scroll-content when a document loads; re-attach like CaretRenderer.
    const host = container.querySelector('#scroll-content') ?? container;
    if (surface.parentElement !== host) host.appendChild(surface);
  };
  const focus = () => {
    ensureAttached();
    surface.focus({ preventScroll: true });
  };
  const refresh = () => {
    if (frame) win?.cancelAnimationFrame(frame);
    frame = 0;
    ensureAttached();
    positionSurface(surface, ih);
    session.syncFromDocument();
  };
  const scheduleRefresh = () => {
    if (!frame) frame = win?.requestAnimationFrame(refresh) ?? 0;
  };
  // A tap while composing commits by hand before upstream moves the caret.
  const commitBeforeTap = () => session.forceCommit();
  const commitBeforeTouch = (event: Event) => {
    if (event.target !== surface) session.forceCommit();
  };
  const onSelectionChange = () => {
    if (doc.activeElement === surface) session.syncSelectionToDocument();
  };
  const viewport = win?.visualViewport ?? null;
  const onViewportResize = () => {
    if (viewport && doc.activeElement === surface) keepCaretVisible(container, surface, viewport);
  };

  const restoreRegister = neutralizeRegister(ih.textarea, focus);
  doc.documentElement.classList.add(NATIVE_IME_ROOT_CLASS);
  ensureAttached();
  wireSurfaceEvents(surface, session, ih, scheduleRefresh);
  const offBus = REFRESH_EVENTS.map((name) => eventBus.on(name, scheduleRefresh));
  container.addEventListener('mousedown', commitBeforeTap, true);
  container.addEventListener('touchstart', commitBeforeTouch, true);
  doc.addEventListener('selectionchange', onSelectionChange);
  viewport?.addEventListener('resize', onViewportResize);

  return {
    surface,
    focus,
    isComposing: () => session.isComposing(),
    currentMirror: () => session.currentMirror(),
    refresh,
    dispose() {
      if (frame) win?.cancelAnimationFrame(frame);
      offBus.forEach((off) => off());
      container.removeEventListener('mousedown', commitBeforeTap, true);
      container.removeEventListener('touchstart', commitBeforeTouch, true);
      doc.removeEventListener('selectionchange', onSelectionChange);
      viewport?.removeEventListener('resize', onViewportResize);
      doc.documentElement.classList.remove(NATIVE_IME_ROOT_CLASS);
      restoreRegister();
      surface.remove();
    },
  };
}
