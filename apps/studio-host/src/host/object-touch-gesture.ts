/**
 * Single-finger touch drags on a selected picture.
 *
 * touchstart is never cancelled, so a long press still opens the context menu and a tap still
 * reaches the editor. The drag only starts once the finger travels past a small slop on a
 * cancelable touchmove; from then on the gesture belongs to HOP and the page does not scroll.
 */
import type { DragSession, DragSpec } from './object-drag-session';

export const TOUCH_DRAG_SLOP_PX = 6;

export interface TouchGestureDeps {
  resolveSpec(clientX: number, clientY: number): DragSpec | null;
  startSession(spec: DragSpec): DragSession;
  endSession(): void;
  isBusy(): boolean;
}

type TouchPoint = { clientX: number; clientY: number };

function firstTouch(list: ArrayLike<TouchPoint> | undefined): TouchPoint | null {
  return list && list.length > 0 ? list[0] : null;
}

export function mountTouchGestures(container: HTMLElement, deps: TouchGestureDeps): () => void {
  let pending: DragSpec | null = null;
  let session: DragSession | null = null;

  const stop = (how: 'finish' | 'cancel', point?: TouchPoint | null) => {
    const current = session;
    session = null;
    pending = null;
    if (!current) return;
    deps.endSession();
    if (how === 'finish' && point) current.finish(point.clientX, point.clientY);
    else current.cancel();
  };

  const onTouchStart = (e: TouchEvent) => {
    if (session) return;
    pending = null;
    const touch = firstTouch(e.touches);
    if (e.touches.length !== 1 || !touch || deps.isBusy()) return;
    pending = deps.resolveSpec(touch.clientX, touch.clientY);
  };

  const beginIfPastSlop = (e: TouchEvent, touch: TouchPoint) => {
    if (!pending) return;
    const travelled = Math.hypot(touch.clientX - pending.startX, touch.clientY - pending.startY);
    // An uncancelable move means the browser owns the gesture (scrolling); keep waiting.
    if (travelled <= TOUCH_DRAG_SLOP_PX || !e.cancelable) return;
    e.preventDefault();
    session = deps.startSession(pending);
    pending = null;
    session.update(touch.clientX, touch.clientY);
  };

  const onTouchMove = (e: TouchEvent) => {
    const touch = firstTouch(e.touches);
    if (e.touches.length !== 1 || !touch) {
      if (session) stop('cancel');
      pending = null;
      return;
    }
    if (!session) {
      beginIfPastSlop(e, touch);
      return;
    }
    if (e.cancelable) e.preventDefault();
    session.update(touch.clientX, touch.clientY);
  };

  const onTouchEnd = (e: TouchEvent) => {
    if (!session) {
      pending = null;
      return;
    }
    if (e.cancelable) e.preventDefault();
    stop('finish', firstTouch(e.changedTouches));
  };

  const onTouchCancel = () => stop('cancel');

  container.addEventListener('touchstart', onTouchStart, { capture: true, passive: false });
  container.addEventListener('touchmove', onTouchMove, { capture: true, passive: false });
  container.addEventListener('touchend', onTouchEnd, { capture: true, passive: false });
  container.addEventListener('touchcancel', onTouchCancel, true);
  return () => {
    stop('cancel');
    container.removeEventListener('touchstart', onTouchStart, true);
    container.removeEventListener('touchmove', onTouchMove, true);
    container.removeEventListener('touchend', onTouchEnd, true);
    container.removeEventListener('touchcancel', onTouchCancel, true);
  };
}
