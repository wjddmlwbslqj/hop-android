/**
 * Native Android floating text toolbar (Cut / Copy / Paste / Select all) for the canvas editor.
 *
 * The document is drawn on a canvas, so Chrome cannot place its own selection toolbar. A
 * long-press selects the word under the finger, a tap on the caret toggles Paste/Select all,
 * and a touch selection shows Cut/Copy; menu clicks come back from Kotlin as
 * `hop-android-text-action` events and run the normal edit commands.
 */
import {
  canShowAndroidTextActions,
  hideAndroidTextActions,
  showAndroidTextActions,
  subscribeAndroidTextAction,
  type AndroidContentRect,
  type AndroidTextAction,
} from '../core/android-bridge';
import {
  positionContextKey,
  readMirrorContext,
  selectInDocument,
  type ImeInputHandler,
  type ImePosition,
} from './android-ime-document';
import { wordRangeAt } from './android-ime-model';

const ACTION_COMMANDS: Record<AndroidTextAction, string> = {
  cut: 'edit:cut',
  copy: 'edit:copy',
  paste: 'edit:paste',
  'select-all': 'edit:select-all',
};
const TOUCH_GESTURE_MS = 1500;
const TAP_MAX_MS = 450;
const SELECTION_SETTLE_MS = 220;

interface RectLike {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

interface ViewportLike {
  offsetLeft: number;
  offsetTop: number;
  scale: number;
}

export interface TextActionsDispatcher {
  dispatch(commandId: string): unknown;
}

export interface TextActionsOptions {
  /** Elements that count as "typing" (the IME surface); typing hides the bar. */
  typingTarget?: HTMLElement | null;
}

export function textActionCommand(action: AndroidTextAction): string {
  return ACTION_COMMANDS[action];
}

export function unionRects(rects: readonly RectLike[]): RectLike | null {
  const visible = rects.filter((r) => r.right > r.left || r.bottom > r.top);
  if (visible.length === 0) return null;
  return {
    left: Math.min(...visible.map((r) => r.left)),
    top: Math.min(...visible.map((r) => r.top)),
    right: Math.max(...visible.map((r) => r.right)),
    bottom: Math.max(...visible.map((r) => r.bottom)),
  };
}

/** Client (layout viewport) CSS px to WebView CSS px, honouring pinch zoom. */
export function toWebViewRect(rect: RectLike, viewport: ViewportLike | null): AndroidContentRect {
  const scale = viewport && viewport.scale > 0 ? viewport.scale : 1;
  const dx = viewport?.offsetLeft ?? 0;
  const dy = viewport?.offsetTop ?? 0;
  return {
    left: (rect.left - dx) * scale,
    top: (rect.top - dy) * scale,
    right: (rect.right - dx) * scale,
    bottom: (rect.bottom - dy) * scale,
  };
}

function positionSignature(pos: ImePosition): string {
  return `${positionContextKey(pos)}@${pos.charOffset}`;
}

function hasTextSelection(ih: ImeInputHandler): boolean {
  const sel = ih.cursor.hasSelection() ? ih.cursor.getSelectionOrdered() : null;
  return Boolean(sel && positionSignature(sel.start) !== positionSignature(sel.end));
}

function isObjectMode(ih: ImeInputHandler): boolean {
  const c = ih.cursor;
  return Boolean(c.isInPictureObjectSelection?.() || c.isInTableObjectSelection?.() || c.isInCellSelectionMode?.());
}

function selectionSignature(ih: ImeInputHandler): string {
  const sel = ih.cursor.getSelectionOrdered();
  return sel ? `${positionSignature(sel.start)}~${positionSignature(sel.end)}` : '';
}

function anchorRect(container: HTMLElement, selection: boolean): RectLike | null {
  if (selection) {
    const parts = [...container.querySelectorAll<HTMLElement>('.selection-highlight')]
      .filter((el) => el.style.display !== 'none')
      .map((el) => el.getBoundingClientRect());
    const union = unionRects(parts);
    if (union) return union;
  }
  const caret = container.querySelector<HTMLElement>('.caret');
  const rect = caret?.getBoundingClientRect();
  return rect && rect.height > 0 ? rect : null;
}

/** Selects the word at the caret (long-press), using the paragraph text the IME mirrors. */
function selectWordAtCaret(ih: ImeInputHandler): void {
  if (hasTextSelection(ih)) return;
  const ctx = readMirrorContext(ih, null);
  const range = ctx ? wordRangeAt(ctx.text, ctx.selStart) : null;
  if (!ctx || !range) return;
  selectInDocument(ih, ctx, range.from, range.to);
  ih.updateCaret(true);
}

function placeCaretAt(target: EventTarget, clientX: number, clientY: number): void {
  const init = { bubbles: true, cancelable: true, clientX, clientY, button: 0, detail: 1 };
  target.dispatchEvent(new MouseEvent('mousedown', { ...init, buttons: 1 }));
  target.dispatchEvent(new MouseEvent('mouseup', { ...init, buttons: 0 }));
}

export function mountAndroidTextActions(
  container: HTMLElement,
  ih: ImeInputHandler,
  eventBus: { on(event: string, handler: () => void): () => void },
  dispatcher: TextActionsDispatcher,
  options: TextActionsOptions = {},
): (() => void) | null {
  if (!canShowAndroidTextActions()) return null;
  const doc = container.ownerDocument;
  const win = doc.defaultView;
  const replayed = new WeakSet<Event>();
  let shown: 'none' | 'caret' | 'selection' = 'none';
  let shownSignature = '';
  let lastTouchAt = -Infinity;
  let tapStart: { at: number; position: string } | null = null;
  let settleTimer = 0;

  const hide = () => {
    if (shown === 'none') return;
    shown = 'none';
    shownSignature = '';
    hideAndroidTextActions();
  };
  const show = (selection: boolean) => {
    const rect = anchorRect(container, selection);
    if (!rect || !showAndroidTextActions(toWebViewRect(rect, win?.visualViewport ?? null), selection)) return;
    shown = selection ? 'selection' : 'caret';
    shownSignature = selectionSignature(ih);
  };
  const recentTouch = () => (win?.performance.now() ?? 0) - lastTouchAt < TOUCH_GESTURE_MS;

  const onTouchStart = () => {
    lastTouchAt = win?.performance.now() ?? 0;
    tapStart = { at: lastTouchAt, position: positionSignature(ih.cursor.getPosition()) };
  };
  const onContextMenu = (event: MouseEvent) => {
    if (replayed.has(event) || !recentTouch() || isObjectMode(ih) || !ih.isActive()) return;
    if (!(event.target as Element | null)?.closest?.('#scroll-content')) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    // Long-press selects the word under the finger, like native Android text fields.
    if (event.target) placeCaretAt(event.target, event.clientX, event.clientY);
    if (isObjectMode(ih)) {
      // The long-press landed on a picture or table: keep upstream's object menu.
      const replay = new MouseEvent('contextmenu', event);
      replayed.add(replay);
      event.target?.dispatchEvent(replay);
      return;
    }
    selectWordAtCaret(ih);
    show(hasTextSelection(ih));
  };
  const onClick = () => {
    const tap = tapStart;
    tapStart = null;
    if (!tap || (win?.performance.now() ?? 0) - tap.at > TAP_MAX_MS) return;
    const sameCaret = positionSignature(ih.cursor.getPosition()) === tap.position && !hasTextSelection(ih);
    if (sameCaret && shown !== 'caret' && !isObjectMode(ih)) show(false);
    else hide();
  };
  const onCursorChanged = () => {
    win?.clearTimeout(settleTimer);
    settleTimer = win?.setTimeout(() => {
      if (!hasTextSelection(ih)) {
        if (shown === 'selection') hide();
        return;
      }
      if (recentTouch() && (shown !== 'selection' || shownSignature !== selectionSignature(ih))) show(true);
    }, SELECTION_SETTLE_MS) ?? 0;
  };

  const offAction = subscribeAndroidTextAction((action) => {
    shown = 'none';
    if (action === 'select-all') lastTouchAt = win?.performance.now() ?? 0;
    dispatcher.dispatch(textActionCommand(action));
  });
  const offBus = ['cursor-rect-updated', 'history-jumped'].map((name) => eventBus.on(name, onCursorChanged));
  const typing = options.typingTarget ?? null;
  container.addEventListener('touchstart', onTouchStart, { capture: true, passive: true });
  container.addEventListener('contextmenu', onContextMenu, true);
  container.addEventListener('click', onClick);
  container.addEventListener('scroll', hide, { passive: true });
  typing?.addEventListener('keydown', hide);
  typing?.addEventListener('compositionstart', hide);
  typing?.addEventListener('beforeinput', hide);

  return () => {
    win?.clearTimeout(settleTimer);
    offAction();
    offBus.forEach((off) => off());
    container.removeEventListener('touchstart', onTouchStart, true);
    container.removeEventListener('contextmenu', onContextMenu, true);
    container.removeEventListener('click', onClick);
    container.removeEventListener('scroll', hide);
    typing?.removeEventListener('keydown', hide);
    typing?.removeEventListener('compositionstart', hide);
    typing?.removeEventListener('beforeinput', hide);
    hide();
  };
}
