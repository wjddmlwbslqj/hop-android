/**
 * Lazy page thumbnails for the page panel.
 *
 * Only thumbnails near the visible part of the list are rendered (IntersectionObserver),
 * one page per idle slice so the editor's own page scheduler keeps priority. A rendered
 * bitmap is keyed by document generation + layout revision + page + width; thumbnails
 * that scroll far away drop their bitmap to bound memory on phones.
 */
import type { WasmBridge } from '@/upstream/core';

interface ThumbnailSlot {
  page: number;
  canvas: HTMLCanvasElement;
  renderedKey: string | null;
  visible: boolean;
  imageRetryKey: string | null;
}

/** Images decode asynchronously inside the renderer; repaint once after this delay. */
const IMAGE_RETRY_MS = 1500;
const IDLE_TIMEOUT_MS = 400;
const MAX_DEVICE_PIXEL_RATIO = 2;

type IdleWindow = Window & {
  requestIdleCallback?: (callback: (deadline: IdleDeadline) => void, options?: { timeout: number }) => number;
  cancelIdleCallback?: (handle: number) => void;
};

export class PageThumbnails {
  private revision = 0;
  private readonly slots = new Map<HTMLCanvasElement, ThumbnailSlot>();
  private readonly queue = new Set<ThumbnailSlot>();
  private idleHandle: number | null = null;
  private readonly observer: IntersectionObserver;

  constructor(
    private readonly wasm: WasmBridge,
    scrollRoot: HTMLElement,
    private readonly cssWidth: () => number,
  ) {
    this.observer = new IntersectionObserver((entries) => this.onIntersect(entries), {
      root: scrollRoot,
      rootMargin: '240px 0px',
    });
  }

  attach(canvas: HTMLCanvasElement, page: number): void {
    this.slots.set(canvas, { page, canvas, renderedKey: null, visible: false, imageRetryKey: null });
    this.observer.observe(canvas);
  }

  /** Re-targets a reused list item to another page. */
  setPage(canvas: HTMLCanvasElement, page: number): void {
    const slot = this.slots.get(canvas);
    if (!slot || slot.page === page) return;
    slot.page = page;
    slot.renderedKey = null;
    if (slot.visible) this.enqueue(slot);
  }

  detach(canvas: HTMLCanvasElement): void {
    const slot = this.slots.get(canvas);
    if (!slot) return;
    this.observer.unobserve(canvas);
    this.queue.delete(slot);
    this.slots.delete(canvas);
  }

  /** Marks every thumbnail stale; visible ones repaint on idle, the old bitmap stays until then. */
  invalidate(): void {
    this.revision += 1;
    for (const slot of this.slots.values()) {
      if (slot.visible) this.enqueue(slot);
    }
  }

  dispose(): void {
    this.observer.disconnect();
    this.cancelIdle();
    this.queue.clear();
    this.slots.clear();
  }

  private keyOf(slot: ThumbnailSlot): string {
    return `${this.wasm.documentGeneration}:${this.revision}:${slot.page}:${this.cssWidth()}`;
  }

  private onIntersect(entries: IntersectionObserverEntry[]): void {
    for (const entry of entries) {
      const slot = this.slots.get(entry.target as HTMLCanvasElement);
      if (!slot) continue;
      slot.visible = entry.isIntersecting;
      if (slot.visible) this.enqueue(slot);
      else this.release(slot);
    }
  }

  private release(slot: ThumbnailSlot): void {
    this.queue.delete(slot);
    if (slot.renderedKey === null) return;
    slot.canvas.width = 0;
    slot.canvas.height = 0;
    slot.renderedKey = null;
  }

  private enqueue(slot: ThumbnailSlot): void {
    if (slot.renderedKey === this.keyOf(slot)) return;
    this.queue.add(slot);
    this.scheduleIdle();
  }

  private scheduleIdle(): void {
    if (this.idleHandle !== null || this.queue.size === 0) return;
    const idleWindow = window as IdleWindow;
    if (idleWindow.requestIdleCallback) {
      this.idleHandle = idleWindow.requestIdleCallback(() => this.drainOne(), { timeout: IDLE_TIMEOUT_MS });
    } else {
      this.idleHandle = window.setTimeout(() => this.drainOne(), 32);
    }
  }

  private cancelIdle(): void {
    if (this.idleHandle === null) return;
    const idleWindow = window as IdleWindow;
    if (idleWindow.cancelIdleCallback) idleWindow.cancelIdleCallback(this.idleHandle);
    else window.clearTimeout(this.idleHandle);
    this.idleHandle = null;
  }

  private drainOne(): void {
    this.idleHandle = null;
    const next = this.queue.values().next();
    if (!next.done) {
      this.queue.delete(next.value);
      this.render(next.value);
    }
    this.scheduleIdle();
  }

  private render(slot: ThumbnailSlot): void {
    if (!slot.visible || this.wasm.pageCount === 0 || slot.page >= this.wasm.pageCount) return;
    const key = this.keyOf(slot);
    try {
      const pageWidth = this.wasm.getPageInfo(slot.page).width;
      const pixelRatio = Math.min(window.devicePixelRatio || 1, MAX_DEVICE_PIXEL_RATIO);
      const scale = (this.cssWidth() * pixelRatio) / Math.max(1, pageWidth);
      this.wasm.renderPageToCanvasFiltered(slot.page, slot.canvas, scale, 'all', 'screen');
      slot.renderedKey = key;
      slot.canvas.dataset.rendered = 'true';
      this.scheduleImageRetry(slot, key);
    } catch (error) {
      console.warn('[page-panel] thumbnail render failed:', error);
    }
  }

  private scheduleImageRetry(slot: ThumbnailSlot, key: string): void {
    if (slot.imageRetryKey === key || !this.pageHasImages(slot.page)) return;
    slot.imageRetryKey = key;
    window.setTimeout(() => {
      if (slot.renderedKey !== key || !this.slots.has(slot.canvas)) return;
      slot.renderedKey = null;
      this.enqueue(slot);
    }, IMAGE_RETRY_MS);
  }

  private pageHasImages(page: number): boolean {
    try {
      return this.wasm.getPageControlLayout(page).controls.some((control) => control.type === 'image');
    } catch {
      return false;
    }
  }
}
