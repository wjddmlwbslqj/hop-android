/**
 * Android hardware Back closes the topmost HOP overlay first (mob-13); with nothing open the WebView keeps its
 * existing behaviour. Thin DOM glue over `core/back-stack.ts`: a MutationObserver (filtered to overlay changes) lists the visible overlays,
 * popstate closes the topmost one with its own close button (or Escape, which every listed overlay handles).
 * `window.__hopHandleBack()` is the same action for a native onBackPressed hook (returns true when consumed).
 */
import { BackStack } from '../core/back-stack';

interface BackOverlaySpec {
  key: string;
  selector: string;
  /** close button inside the overlay; `self` clicks the matched element; absent = Escape */
  close?: string;
}

/** Order only matters when two overlays appear in the same frame (later = on top). */
export const BACK_OVERLAYS: readonly BackOverlaySpec[] = [
  { key: 'focus-doc', selector: '#hop-focus-exit', close: 'self' },
  { key: 'focus-sheet', selector: '.hop-sh-focus-exit', close: 'self' },
  { key: 'focus-slide', selector: '.hop-sl-focus-exit', close: 'self' },
  { key: 'slide-outline', selector: '#hop-slide-outline', close: '.hop-so-close' },
  { key: 'side-sheet', selector: '.hop-ts-pane', close: '.hop-ts-close' },
  { key: 'doc-canvas', selector: '.hop-dc-pane', close: '.hop-dc-close' },
  { key: 'sheet-find', selector: '.hop-sh-find-bar' },
  { key: 'slide-find', selector: '.hop-sf-bar' },
  { key: 'slide-sorter', selector: '#hop-slide-sorter' },
  { key: 'slideshow', selector: '#hop-slideshow-overlay' },
  { key: 'slide-presenter', selector: '#hop-slide-presenter' },
  { key: 'headings', selector: '#hop-headings-panel', close: '.hop-hp-close' },
  { key: 'selection-pane', selector: '#hop-selection-pane', close: '.hop-sp-close' },
  { key: 'slide-dialog', selector: '.hop-sl-dialog-backdrop', close: '.hop-sl-dialog-close' },
  { key: 'slide-print', selector: '#hop-slide-print-dialog' },
  { key: 'doc-canvas-dialog', selector: '.hop-dc-backdrop' },
  { key: 'word-count', selector: '#hop-word-count-backdrop', close: '.hop-wc-close' },
  { key: 'theme', selector: '#hop-theme-backdrop' },
  { key: 'tell-me', selector: '#hop-tell-me-backdrop' },
  { key: 'doc-to-deck', selector: '#hop-doc-to-deck-backdrop', close: '.hop-d2d-close' },
  { key: 'drive-explorer', selector: '#hop-drive-explorer-backdrop' },
  { key: 'drive-connect', selector: '#hop-drive-connect-backdrop' },
  { key: 'drive-prompt', selector: '#hop-drive-prompt-backdrop' },
  { key: 'modal', selector: '.modal-overlay', close: '.dialog-close' },
];

const OVERLAY_SELECTOR = BACK_OVERLAYS.map((spec) => spec.selector).join(', ');

/** Duck-typed DOM node so the filter is testable without a DOM. */
interface NodeLike {
  nodeType: number;
  matches?(selector: string): boolean;
  querySelector?(selector: string): unknown;
}

interface MutationLike {
  type: string;
  attributeName?: string | null;
  target: NodeLike;
  addedNodes: ArrayLike<NodeLike>;
  removedNodes: ArrayLike<NodeLike>;
}

const ELEMENT_NODE = 1;

function isOverlay(node: NodeLike): boolean {
  return node.nodeType === ELEMENT_NODE && Boolean(node.matches?.(OVERLAY_SELECTOR));
}

function holdsOverlay(node: NodeLike): boolean {
  return isOverlay(node) || (node.nodeType === ELEMENT_NODE && Boolean(node.querySelector?.(OVERLAY_SELECTOR)));
}

/**
 * Only mutations that can show or hide a listed overlay re-sync the Back stack. Grid scrolling, cell styling and
 * object drags change `style` / `class` on every frame; they touch no overlay and are dropped here, before any
 * document-wide query or layout read. A `style` change counts only on the overlay itself: no overlay is shown or
 * hidden through an ancestor's inline style.
 */
export function isBackRelevantMutation(m: MutationLike): boolean {
  if (m.type === 'attributes') return m.attributeName === 'style' ? isOverlay(m.target) : holdsOverlay(m.target);
  return Array.prototype.some.call(m.addedNodes, holdsOverlay) || Array.prototype.some.call(m.removedNodes, holdsOverlay);
}

function isShown(el: Element): boolean {
  return !(el as HTMLElement).hidden && el.getClientRects().length > 0;
}

function visibleKeys(root: Document): string[] {
  const keys: string[] = [];
  for (const spec of BACK_OVERLAYS) {
    root.querySelectorAll(spec.selector).forEach((el, index) => {
      if (isShown(el)) keys.push(index === 0 ? spec.key : `${spec.key}#${index}`);
    });
  }
  return keys;
}

function closeByKey(root: Document, key: string): void {
  const [base, nth] = key.split('#');
  const spec = BACK_OVERLAYS.find((s) => s.key === base);
  const el = spec ? root.querySelectorAll<HTMLElement>(spec.selector)[Number(nth ?? 0)] : undefined;
  if (!spec || !el) return;
  const button = spec.close === 'self' ? el : spec.close ? el.querySelector<HTMLElement>(spec.close) : null;
  if (button) {
    button.click();
    return;
  }
  const target = (el.contains(root.activeElement) ? root.activeElement : el) as HTMLElement;
  target.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', code: 'Escape', bubbles: true, cancelable: true }));
}

export function installAndroidBackHandler(win: Window = window): () => void {
  const doc = win.document;
  const stack = new BackStack(
    { pushState: (data, unused) => win.history.pushState(data, unused), back: () => win.history.back(), go: (delta) => win.history.go(delta) },
    (key) => closeByKey(doc, key),
  );
  let scheduled = false;
  const schedule = () => {
    if (scheduled) return;
    scheduled = true;
    win.requestAnimationFrame(() => {
      scheduled = false;
      stack.sync(visibleKeys(doc));
    });
  };
  const observer = new MutationObserver((records) => {
    if (!scheduled && records.some(isBackRelevantMutation)) schedule();
  });
  observer.observe(doc.body, { subtree: true, childList: true, attributes: true, attributeFilter: ['hidden', 'class', 'style', 'data-view-mode'] });
  const onPop = () => {
    stack.onPopState();
    schedule();
  };
  win.addEventListener('popstate', onPop);
  (win as Window & { __hopHandleBack?: () => boolean }).__hopHandleBack = () => {
    if (stack.depth() === 0) return false;
    win.history.back();
    return true;
  };
  return () => {
    observer.disconnect();
    win.removeEventListener('popstate', onPop);
  };
}
