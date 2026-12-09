/**
 * Modal shell shared by the slide dialogs (statistics, export): backdrop + dialog in the word-count pattern.
 *
 *  - Esc / backdrop click / close button dismiss (a dialog can veto it while work is running);
 *  - Tab stays inside the dialog and the focus returns to the opener on close;
 *  - every keydown stays inside: the slide host listens on `window`, so Delete / Ctrl+Z typed while a dialog button
 *    has focus must never reach the deck;
 *  - Esc during an IME composition belongs to the IME.
 */
import { isComposingKeyEvent } from './slide-key-guard';

export interface SlideModalOptions {
  id: string;
  /** class of the dialog element, e.g. `hop-sst-dialog` */
  className: string;
  title: string;
  closeLabel: string;
  /** return false to keep the dialog open on Esc / backdrop / close (an export is running) */
  canDismiss?: () => boolean;
  onClose?: () => void;
}

export interface SlideModal {
  backdrop: HTMLElement;
  dialog: HTMLElement;
  /** scrollable middle part */
  body: HTMLElement;
  footer: HTMLElement;
  closeButton: HTMLButtonElement;
  isOpen(): boolean;
  close(): void;
}

const FOCUSABLE = 'button:not([disabled]), [href], input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])';

function focusables(root: HTMLElement): HTMLElement[] {
  return Array.from(root.querySelectorAll<HTMLElement>(FOCUSABLE)).filter((el) => !el.hidden && el.getClientRects().length > 0);
}

function trapTab(dialog: HTMLElement, e: KeyboardEvent): void {
  const items = focusables(dialog);
  if (items.length === 0) {
    e.preventDefault();
    return;
  }
  const first = items[0];
  const last = items[items.length - 1];
  const active = document.activeElement;
  if (e.shiftKey && (active === first || !dialog.contains(active))) {
    e.preventDefault();
    last.focus();
  } else if (!e.shiftKey && (active === last || !dialog.contains(active))) {
    e.preventDefault();
    first.focus();
  }
}

export function openSlideModal(options: SlideModalOptions): SlideModal {
  document.getElementById(options.id)?.remove();
  const opener = document.activeElement instanceof HTMLElement ? document.activeElement : null;
  let open = true;

  const backdrop = document.createElement('div');
  backdrop.id = options.id;
  backdrop.className = 'hop-sl-dialog-backdrop';
  const dialog = document.createElement('div');
  dialog.className = `hop-sl-dialog ${options.className}`;
  dialog.setAttribute('role', 'dialog');
  dialog.setAttribute('aria-modal', 'true');
  const titleId = `${options.id}-title`;
  dialog.setAttribute('aria-labelledby', titleId);

  const header = document.createElement('div');
  header.className = 'hop-sl-dialog-header';
  const title = document.createElement('h3');
  title.id = titleId;
  title.textContent = options.title;
  const closeButton = document.createElement('button');
  closeButton.type = 'button';
  closeButton.className = 'hop-sl-dialog-close';
  closeButton.setAttribute('aria-label', options.closeLabel);
  closeButton.textContent = '✕';
  header.append(title, closeButton);

  const body = document.createElement('div');
  body.className = 'hop-sl-dialog-body';
  const footer = document.createElement('div');
  footer.className = 'hop-sl-dialog-footer';
  dialog.append(header, body, footer);
  backdrop.appendChild(dialog);

  const close = () => {
    if (!open) return;
    open = false;
    backdrop.remove();
    options.onClose?.();
    if (opener?.isConnected) opener.focus({ preventScroll: true });
  };
  const dismiss = () => {
    if (options.canDismiss && !options.canDismiss()) return;
    close();
  };

  closeButton.addEventListener('click', dismiss);
  backdrop.addEventListener('mousedown', (e) => {
    if (e.target === backdrop) dismiss();
  });
  backdrop.addEventListener('keydown', (e) => {
    e.stopPropagation();
    if (isComposingKeyEvent(e)) return;
    if (e.key === 'Escape') {
      e.preventDefault();
      dismiss();
    } else if (e.key === 'Tab') {
      trapTab(dialog, e);
    }
  });
  document.body.appendChild(backdrop);

  return { backdrop, dialog, body, footer, closeButton, isOpen: () => open, close };
}
