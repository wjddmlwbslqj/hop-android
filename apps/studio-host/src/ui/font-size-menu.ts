/**
 * Font size dropdown next to the style bar's size box (preset sizes plus the current value), so
 * touch users can pick a size without the on-screen keyboard. The size box itself asks for a
 * decimal keypad, and the style bar stays visible while it is in use (see style-bar-pin.ts).
 */
import { createToolbarPopup } from './toolbar-popup';
import { mountStyleBarPin } from './style-bar-pin';
import { t } from '../hop-i18n';

export const FONT_SIZE_PRESETS = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 32, 36, 40, 48, 54, 60, 66, 72];

/** Preset sizes plus the current size (when valid and not a preset), ascending. */
export function fontSizeMenuValues(current: number): number[] {
  const values = [...FONT_SIZE_PRESETS];
  if (Number.isFinite(current) && current > 0 && !values.some((v) => Math.abs(v - current) < 0.05)) {
    values.push(Math.round(current * 10) / 10);
  }
  return values.sort((a, b) => a - b);
}

function formatSize(pt: number): string {
  return Number.isInteger(pt) ? String(pt) : pt.toFixed(1);
}

function buildItems(doc: Document, panel: HTMLElement, current: number, pick: (pt: number) => void): void {
  panel.replaceChildren();
  for (const pt of fontSizeMenuValues(current)) {
    const item = doc.createElement('button');
    item.type = 'button';
    item.className = 'sb-dropdown-item hop-size-menu-item';
    item.setAttribute('role', 'option');
    const selected = Math.abs(pt - current) < 0.05;
    item.setAttribute('aria-selected', String(selected));
    if (selected) item.classList.add('active');
    item.textContent = formatSize(pt);
    // Keep the editor caret/selection: never let the menu take focus.
    item.addEventListener('mousedown', (e) => e.preventDefault());
    item.addEventListener('click', () => pick(pt));
    panel.appendChild(item);
  }
}

export interface FontSizeMenu {
  open(): void;
  close(): void;
  dispose(): void;
}

export function mountFontSizeMenu(input: HTMLInputElement, onPick: (pt: number) => void): FontSizeMenu | null {
  const doc = input.ownerDocument;
  const group = typeof input.closest === 'function' ? input.closest('.sb-size-group') : null;
  if (!doc || !group) return null;
  input.setAttribute('inputmode', 'decimal');
  input.setAttribute('enterkeyhint', 'done');

  const host = doc.createElement('span');
  host.className = 'sb-dropdown hop-size-menu-host';
  const button = doc.createElement('button');
  button.type = 'button';
  button.className = 'sb-arrow hop-size-menu-btn';
  button.textContent = '▾';
  button.title = t('hop.fontSize.menu');
  button.setAttribute('aria-label', t('hop.fontSize.menu'));
  button.setAttribute('aria-haspopup', 'listbox');
  const panel = doc.createElement('div');
  panel.className = 'sb-dropdown-menu hop-size-menu';
  panel.setAttribute('role', 'listbox');
  host.append(button, panel);
  const unit = group.querySelector('.sb-size-unit');
  group.insertBefore(host, unit?.nextSibling ?? null);

  const popup = createToolbarPopup(host, button, panel);
  const pick = (pt: number) => {
    popup.close();
    onPick(pt);
  };
  const open = () => {
    buildItems(doc, panel, parseFloat(input.value), pick);
    popup.open();
    panel.querySelector<HTMLElement>('.active')?.scrollIntoView?.({ block: 'nearest' });
  };
  button.addEventListener('mousedown', (e) => e.preventDefault());
  button.addEventListener('click', () => (panel.hidden ? open() : popup.close()));

  const styleBar = input.closest<HTMLElement>('#style-bar');
  const unpin = styleBar ? mountStyleBarPin(styleBar) : () => {};
  return {
    open,
    close: popup.close,
    dispose: () => {
      popup.close();
      unpin();
      host.remove();
    },
  };
}
