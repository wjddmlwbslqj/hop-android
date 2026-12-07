interface Popup {
  host: HTMLElement;
  panel: HTMLElement;
  button: HTMLButtonElement;
  close(): void;
}

const activePopups = new WeakMap<Document, Popup>();
const observedDocuments = new WeakSet<Document>();

function isEventInsidePopup(active: Popup, target: EventTarget | null): boolean {
  const node = target as Node | null;
  if (!node) return false;
  return active.host.contains(node) || active.panel.contains(node);
}

function observePopups(doc: Document): void {
  if (observedDocuments.has(doc)) return;
  observedDocuments.add(doc);
  const closeOutside = (event: Event) => {
    const active = activePopups.get(doc);
    if (active && !isEventInsidePopup(active, event.target)) active.close();
  };
  doc.addEventListener('mousedown', closeOutside, true);
  doc.addEventListener('focusin', closeOutside);
  doc.addEventListener('keydown', (event) => {
    const active = activePopups.get(doc);
    if (event.key !== 'Escape' || !active) return;
    event.stopPropagation();
    active.close();
    active.button.focus();
  }, true);
}

function shouldUsePortal(doc: Document, anchorEl: HTMLElement): boolean {
  if (typeof window === 'undefined' || !doc.body || typeof doc.body.appendChild !== 'function') {
    return false;
  }
  if (typeof anchorEl.getBoundingClientRect !== 'function') return false;
  const rect = anchorEl.getBoundingClientRect();
  return rect.width > 0 || rect.height > 0;
}

function clearPortalStyles(panel: HTMLElement): void {
  if (typeof panel.classList?.remove === 'function') {
    panel.classList.remove('hop-portal-open');
  } else if (typeof panel.classList?.toggle === 'function') {
    panel.classList.toggle('hop-portal-open', false);
  }
  const style = panel.style;
  if (!style || typeof style.removeProperty !== 'function') return;
  style.removeProperty('position');
  style.removeProperty('top');
  style.removeProperty('left');
  style.removeProperty('right');
  style.removeProperty('bottom');
  style.removeProperty('min-width');
  style.removeProperty('max-height');
  style.removeProperty('z-index');
  style.removeProperty('visibility');
}

function positionPortalPanel(host: HTMLElement, button: HTMLElement, panel: HTMLElement): void {
  const rect = button.getBoundingClientRect();
  const hostRect = typeof host.getBoundingClientRect === 'function' ? host.getBoundingClientRect() : rect;
  const alignRect = panel.classList.contains('tb-split-menu') && hostRect.width > 0 ? hostRect : rect;
  const vw = window.innerWidth || document.documentElement?.clientWidth || 1024;
  const vh = window.innerHeight || document.documentElement?.clientHeight || 768;
  const margin = 8;

  panel.style.position = 'fixed';
  panel.style.right = 'auto';
  panel.style.bottom = 'auto';
  panel.style.zIndex = '12000';
  if (panel.classList.contains('custom-select-menu') && alignRect.width > 0) {
    panel.style.minWidth = `${Math.round(alignRect.width)}px`;
  }

  const panelRect = panel.getBoundingClientRect();
  const panelWidth = Math.max(panelRect.width || 0, alignRect.width || 0);
  const belowSpace = vh - alignRect.bottom - margin;
  const aboveSpace = alignRect.top - margin;
  const openAbove = belowSpace < Math.min(panelRect.height || 180, 180) && aboveSpace > belowSpace;
  const availableHeight = Math.max(100, (openAbove ? aboveSpace : belowSpace) - 4);

  panel.style.maxHeight = `${Math.min(Math.round(availableHeight), 320)}px`;
  const constrainedHeight = Math.min(panelRect.height || availableHeight, availableHeight);
  const top = openAbove
    ? Math.max(margin, alignRect.top - constrainedHeight - 2)
    : Math.min(Math.max(margin, alignRect.bottom + 2), vh - margin - Math.min(constrainedHeight, 120));
  const left = Math.max(margin, Math.min(alignRect.left, vw - panelWidth - margin));

  panel.style.top = `${Math.round(top)}px`;
  panel.style.left = `${Math.round(left)}px`;
}

export function closeToolbarPopup(): void {
  activePopups.get(document)?.close();
}

export function createToolbarPopup(host: HTMLElement, button: HTMLButtonElement, panel: HTMLElement) {
  const doc = document;
  observePopups(doc);
  let originParent: Node | null = null;
  let originNextSibling: Node | null = null;
  let detachReposition: (() => void) | null = null;

  const setOpen = (open: boolean) => {
    panel.hidden = !open;
    host.classList.toggle('open', open);
    button.setAttribute('aria-expanded', String(open));
  };

  const restoreFromPortal = () => {
    detachReposition?.();
    detachReposition = null;
    clearPortalStyles(panel);
    if (originParent && panel.parentNode === doc.body) {
      const sibling = originNextSibling && originNextSibling.parentNode === originParent ? originNextSibling : null;
      originParent.insertBefore(panel, sibling);
    }
    originParent = null;
    originNextSibling = null;
  };

  const mountToPortal = () => {
    if (!shouldUsePortal(doc, button)) return;
    originParent = panel.parentNode;
    originNextSibling = panel.nextSibling;
    if (panel.parentNode !== doc.body) {
      doc.body.appendChild(panel);
    }
    panel.classList.add('hop-portal-open');
    const syncPosition = (event?: Event) => {
      if (event?.type === 'scroll') {
        const target = event.target as Node | null;
        if (target && (target === panel || panel.contains(target))) return;
      }
      if (panel.hidden) return;
      positionPortalPanel(host, button, panel);
    };
    syncPosition();
    window.addEventListener('resize', syncPosition);
    window.addEventListener('scroll', syncPosition, true);
    detachReposition = () => {
      window.removeEventListener('resize', syncPosition);
      window.removeEventListener('scroll', syncPosition, true);
    };
  };

  const close = () => {
    setOpen(false);
    restoreFromPortal();
    if (activePopups.get(doc)?.host === host) activePopups.delete(doc);
  };

  const open = () => {
    if (button.disabled) return;
    activePopups.get(doc)?.close();
    setOpen(true);
    mountToPortal();
    activePopups.set(doc, { host, panel, button, close });
  };

  close();
  return { open, close, toggle: () => { if (panel.hidden) open(); else close(); } };
}

export function observeStyleOverflowPortal(root: ParentNode = document): () => void {
  const host = root.querySelector('.sb-overflow-host') as HTMLElement | null;
  const button = root.querySelector('#btn-style-overflow') as HTMLElement | null;
  const panel = root.querySelector('.sb-overflow-panel') as HTMLElement | null;
  if (!host || !button || !panel || typeof MutationObserver === 'undefined') {
    return () => {};
  }
  const doc = host.ownerDocument || document;
  let originParent: Node | null = null;
  let originNextSibling: Node | null = null;
  let detachScroll: (() => void) | null = null;

  const restore = () => {
    detachScroll?.();
    detachScroll = null;
    clearPortalStyles(panel);
    if (originParent && panel.parentNode === doc.body) {
      const sibling = originNextSibling && originNextSibling.parentNode === originParent ? originNextSibling : null;
      originParent.insertBefore(panel, sibling);
    }
    originParent = null;
    originNextSibling = null;
  };

  const sync = () => {
    const isOpen = !panel.hidden && host.classList.contains('open');
    if (!isOpen) {
      restore();
      return;
    }
    if (!shouldUsePortal(doc, button)) return;
    if (panel.parentNode !== doc.body) {
      originParent = panel.parentNode;
      originNextSibling = panel.nextSibling;
      doc.body.appendChild(panel);
    }
    panel.classList.add('hop-portal-open');
    const reposition = (event?: Event) => {
      if (event?.type === 'scroll') {
        const target = event.target as Node | null;
        if (target && (target === panel || panel.contains(target))) return;
      }
      if (!panel.hidden) positionPortalPanel(host, button, panel);
    };
    reposition();
    if (!detachScroll) {
      window.addEventListener('resize', reposition);
      window.addEventListener('scroll', reposition, true);
      detachScroll = () => {
        window.removeEventListener('resize', reposition);
        window.removeEventListener('scroll', reposition, true);
      };
    }
  };

  const observer = new MutationObserver(() => sync());
  observer.observe(panel, { attributes: true, attributeFilter: ['hidden'] });
  observer.observe(host, { attributes: true, attributeFilter: ['class'] });
  const unshield = shieldPortaledPanel(doc, panel);
  sync();
  return () => {
    observer.disconnect();
    unshield();
    restore();
  };
}

/**
 * Upstream closes the overflow panel on any document capture `pointerdown` outside its host. Once
 * the panel is portaled to <body> a tap on one of its own buttons counts as "outside", so the panel
 * closed before the click could apply the alignment (touch and mouse alike). Window capture runs
 * first: stop the event there when it targets the portaled panel.
 */
function shieldPortaledPanel(doc: Document, panel: HTMLElement): () => void {
  const win = doc.defaultView ?? (typeof window !== 'undefined' ? window : null);
  if (!win || typeof win.addEventListener !== 'function') return () => {};
  const onPointerDown = (event: Event) => {
    if (panel.hidden || panel.parentNode !== doc.body) return;
    const target = event.target as Node | null;
    if (target && panel.contains(target)) event.stopPropagation();
  };
  win.addEventListener('pointerdown', onPointerDown, true);
  return () => win.removeEventListener('pointerdown', onPointerDown, true);
}
