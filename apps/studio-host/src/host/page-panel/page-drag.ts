/**
 * Drag-to-reorder for the page list with Pointer Events.
 *
 * Mouse drags start after a small movement. Touch and pen drags start with a
 * long-press so that ordinary swipes keep scrolling the list (`touch-action: pan-y`);
 * once a drag is active, `touchmove` is cancelled so the list does not scroll away
 * under the finger. A drop indicator line shows the insertion slot.
 */

export interface PageDragOptions {
  list: HTMLElement;
  indicator: HTMLElement;
  itemSelector: string;
  /** Interactive children (action buttons) that never start a drag. */
  ignoreSelector: string;
  pageOf(item: HTMLElement): number;
  canDrop(from: number, to: number): boolean;
  onDrop(from: number, to: number): void;
}

const LONG_PRESS_MS = 300;
const MOUSE_DRAG_THRESHOLD_PX = 6;
const TOUCH_SLOP_PX = 10;
const AUTO_SCROLL_EDGE_PX = 36;
const AUTO_SCROLL_STEP_PX = 12;

interface DragState {
  pointerId: number;
  pointerType: string;
  item: HTMLElement;
  from: number;
  to: number;
  startX: number;
  startY: number;
  lastY: number;
  active: boolean;
  longPressTimer: number | null;
}

export class PageDragController {
  private state: DragState | null = null;
  private suppressClick = false;
  private autoScrollFrame: number | null = null;
  private readonly listeners: [EventTarget, string, EventListener, AddEventListenerOptions | boolean][];

  constructor(private readonly options: PageDragOptions) {
    const { list } = options;
    this.listeners = [
      [list, 'pointerdown', (e) => this.onPointerDown(e as PointerEvent), false],
      [list, 'pointermove', (e) => this.onPointerMove(e as PointerEvent), false],
      [list, 'pointerup', (e) => this.onPointerEnd(e as PointerEvent, true), false],
      [list, 'pointercancel', (e) => this.onPointerEnd(e as PointerEvent, false), false],
      [list, 'touchmove', (e) => this.onTouchMove(e as TouchEvent), { passive: false }],
      [list, 'click', (e) => this.onClickCapture(e), true],
      [list, 'contextmenu', (e) => { if (this.state) e.preventDefault(); }, false],
      [document, 'keydown', (e) => { if ((e as KeyboardEvent).key === 'Escape') this.finish(false); }, false],
    ];
    for (const [target, type, listener, opts] of this.listeners) target.addEventListener(type, listener, opts);
  }

  dispose(): void {
    this.finish(false);
    for (const [target, type, listener, opts] of this.listeners) target.removeEventListener(type, listener, opts);
  }

  private items(): HTMLElement[] {
    return [...this.options.list.querySelectorAll<HTMLElement>(this.options.itemSelector)];
  }

  private onPointerDown(event: PointerEvent): void {
    const target = event.target as HTMLElement | null;
    if (this.state || event.button !== 0 || !target || target.closest(this.options.ignoreSelector)) return;
    const item = target.closest<HTMLElement>(this.options.itemSelector);
    if (!item || !this.options.list.contains(item)) return;
    const page = this.options.pageOf(item);
    this.state = {
      pointerId: event.pointerId,
      pointerType: event.pointerType,
      item,
      from: page,
      to: page,
      startX: event.clientX,
      startY: event.clientY,
      lastY: event.clientY,
      active: false,
      longPressTimer: event.pointerType === 'mouse' ? null : window.setTimeout(() => this.activate(), LONG_PRESS_MS),
    };
  }

  private onPointerMove(event: PointerEvent): void {
    const state = this.state;
    if (!state || event.pointerId !== state.pointerId) return;
    state.lastY = event.clientY;
    if (state.active) {
      this.updateTarget();
      return;
    }
    const distance = Math.hypot(event.clientX - state.startX, event.clientY - state.startY);
    if (state.pointerType === 'mouse' && distance > MOUSE_DRAG_THRESHOLD_PX) this.activate();
    else if (state.pointerType !== 'mouse' && distance > TOUCH_SLOP_PX) this.finish(false);
  }

  private onPointerEnd(event: PointerEvent, commit: boolean): void {
    if (this.state && event.pointerId === this.state.pointerId) this.finish(commit);
  }

  private onTouchMove(event: TouchEvent): void {
    if (this.state?.active && event.cancelable) event.preventDefault();
  }

  private onClickCapture(event: Event): void {
    if (!this.suppressClick) return;
    this.suppressClick = false;
    event.preventDefault();
    event.stopPropagation();
  }

  private activate(): void {
    const state = this.state;
    if (!state) return;
    state.active = true;
    state.longPressTimer = null;
    state.item.classList.add('is-dragging');
    this.options.list.classList.add('is-reordering');
    try {
      this.options.list.setPointerCapture(state.pointerId);
    } catch {
      // The pointer may already be released; the drag simply ends on the next event.
    }
    if (state.pointerType !== 'mouse') navigator.vibrate?.(10);
    this.updateTarget();
  }

  /** Final index the dragged page would get for the current pointer position. */
  private targetIndex(clientY: number, from: number): number {
    const all = this.items();
    let slot = all.length;
    for (let index = 0; index < all.length; index += 1) {
      const rect = all[index].getBoundingClientRect();
      if (clientY < rect.top + rect.height / 2) {
        slot = index;
        break;
      }
    }
    return slot > from ? slot - 1 : slot;
  }

  private updateTarget(): void {
    const state = this.state;
    if (!state) return;
    state.to = this.targetIndex(state.lastY, state.from);
    this.placeIndicator(state.from, state.to);
    if (this.autoScrollFrame === null) {
      this.autoScrollFrame = window.requestAnimationFrame(() => this.autoScroll());
    }
  }

  private placeIndicator(from: number, to: number): void {
    const { list, indicator } = this.options;
    const all = this.items();
    const slot = to > from ? to + 1 : to;
    const anchor = all[Math.min(slot, all.length - 1)]?.getBoundingClientRect();
    if (!anchor) return;
    const y = slot >= all.length ? anchor.bottom : anchor.top;
    indicator.style.top = `${y - list.getBoundingClientRect().top + list.scrollTop - 2}px`;
    indicator.hidden = to === from || !this.options.canDrop(from, to);
  }

  private autoScroll(): void {
    this.autoScrollFrame = null;
    const state = this.state;
    if (!state?.active) return;
    const { list } = this.options;
    const rect = list.getBoundingClientRect();
    if (state.lastY < rect.top + AUTO_SCROLL_EDGE_PX) list.scrollTop -= AUTO_SCROLL_STEP_PX;
    else if (state.lastY > rect.bottom - AUTO_SCROLL_EDGE_PX) list.scrollTop += AUTO_SCROLL_STEP_PX;
    else return;
    this.updateTarget();
  }

  private finish(commit: boolean): void {
    const state = this.state;
    if (!state) return;
    this.state = null;
    if (state.longPressTimer !== null) window.clearTimeout(state.longPressTimer);
    if (this.autoScrollFrame !== null) window.cancelAnimationFrame(this.autoScrollFrame);
    this.autoScrollFrame = null;
    state.item.classList.remove('is-dragging');
    this.options.list.classList.remove('is-reordering');
    this.options.indicator.hidden = true;
    if (!state.active) return;
    // Swallow the click that follows a mouse drag; touch drags may not produce one.
    this.suppressClick = true;
    window.setTimeout(() => { this.suppressClick = false; }, 400);
    if (commit && state.to !== state.from && this.options.canDrop(state.from, state.to)) {
      this.options.onDrop(state.from, state.to);
    }
  }
}
