/**
 * Floating panel under an anchor button (font list, size list). Opens on `document.body` so no ribbon / panel overflow
 * can clip it, follows the visual viewport (soft keyboard) and closes on outside press, Esc, resize or when its anchor
 * leaves the DOM. Placement maths is `model/popover-place.ts`.
 */
import { placePopover } from '../model/popover-place';

export interface SlidePopoverOptions {
  anchor: HTMLElement;
  /** accessible name of the panel */
  label: string;
  className?: string;
  width?: number;
  maxHeight?: number;
  onOpen?(): void;
  onClose?(): void;
}

export interface SlidePopover {
  readonly element: HTMLElement;
  open(): void;
  close(opts?: { restoreFocus?: boolean }): void;
  isOpen(): boolean;
  reposition(): void;
  destroy(): void;
}

function viewportBox() {
  const vv = window.visualViewport;
  if (vv) return { left: vv.offsetLeft, top: vv.offsetTop, width: vv.width, height: vv.height };
  return { left: 0, top: 0, width: window.innerWidth, height: window.innerHeight };
}

export function createSlidePopover(options: SlidePopoverOptions): SlidePopover {
  const { anchor } = options;
  const panel = document.createElement('div');
  panel.className = `hop-sl-popover${options.className ? ` ${options.className}` : ''}`;
  panel.setAttribute('role', 'dialog');
  panel.setAttribute('aria-label', options.label);
  let opened = false;

  const reposition = () => {
    if (!opened) return;
    if (!anchor.isConnected) {
      close();
      return;
    }
    const r = anchor.getBoundingClientRect();
    const place = placePopover(
      { left: r.left, top: r.top, width: r.width, height: r.height },
      viewportBox(),
      { width: options.width ?? 300, maxHeight: options.maxHeight ?? 360 },
    );
    panel.style.left = `${place.left}px`;
    panel.style.width = `${place.width}px`;
    panel.style.maxHeight = `${place.maxHeight}px`;
    panel.dataset.placement = place.placement;
    panel.style.top = '0px';
    if (place.placement === 'below') {
      panel.style.top = `${place.edge}px`;
    } else {
      panel.style.top = `${Math.max(0, place.edge - panel.offsetHeight)}px`;
    }
  };

  const onPointerDown = (e: Event) => {
    const target = e.target as Node | null;
    if (target && (panel.contains(target) || anchor.contains(target))) return;
    close();
  };
  const onKeyDown = (e: KeyboardEvent) => {
    if (e.key !== 'Escape') return;
    e.preventDefault();
    e.stopPropagation();
    close({ restoreFocus: true });
  };
  const onScroll = (e: Event) => {
    if (e.target instanceof Node && panel.contains(e.target)) return;
    reposition();
  };

  function close(opts?: { restoreFocus?: boolean }) {
    if (!opened) return;
    opened = false;
    document.removeEventListener('pointerdown', onPointerDown, true);
    document.removeEventListener('keydown', onKeyDown, true);
    window.removeEventListener('resize', reposition);
    window.removeEventListener('scroll', onScroll, true);
    window.visualViewport?.removeEventListener('resize', reposition);
    window.visualViewport?.removeEventListener('scroll', reposition);
    panel.remove();
    anchor.setAttribute('aria-expanded', 'false');
    options.onClose?.();
    if (opts?.restoreFocus && anchor.isConnected) anchor.focus({ preventScroll: true });
  }

  function open() {
    if (opened) return;
    opened = true;
    anchor.setAttribute('aria-expanded', 'true');
    document.body.appendChild(panel);
    options.onOpen?.();
    reposition();
    document.addEventListener('pointerdown', onPointerDown, true);
    document.addEventListener('keydown', onKeyDown, true);
    window.addEventListener('resize', reposition);
    window.addEventListener('scroll', onScroll, true);
    window.visualViewport?.addEventListener('resize', reposition);
    window.visualViewport?.addEventListener('scroll', reposition);
  }

  return {
    element: panel,
    open,
    close,
    isOpen: () => opened,
    reposition,
    destroy() {
      close();
    },
  };
}
