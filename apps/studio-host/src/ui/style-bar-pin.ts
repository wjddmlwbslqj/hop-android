/**
 * Upstream hides #style-bar when the viewport is short and narrow (an on-screen keyboard is up).
 * That also hid the size box the user was typing into, and the menus opened from the bar. While
 * focus is inside the bar or one of its popups is open, mark the bar so the scoped CSS override in
 * style-bar-pin.css keeps it visible.
 */
import '../styles/style-bar-pin.css';

export const STYLE_BAR_PINNED_CLASS = 'hop-style-bar-pinned';

function isInUse(styleBar: HTMLElement): boolean {
  const active = styleBar.ownerDocument?.activeElement ?? null;
  const focused = Boolean(active && active !== styleBar.ownerDocument?.body && styleBar.contains(active));
  return focused || styleBar.querySelector('.open') !== null;
}

export function mountStyleBarPin(styleBar: HTMLElement): () => void {
  const update = () => {
    const pinned = isInUse(styleBar);
    if (styleBar.classList.contains(STYLE_BAR_PINNED_CLASS) !== pinned) {
      styleBar.classList.toggle(STYLE_BAR_PINNED_CLASS, pinned);
    }
  };
  // focusout runs before the next element is focused; decide once focus has settled.
  const onFocusOut = () => setTimeout(update, 0);
  styleBar.addEventListener('focusin', update);
  styleBar.addEventListener('focusout', onFocusOut);
  const observer = typeof MutationObserver === 'undefined' ? null : new MutationObserver(update);
  observer?.observe(styleBar, { subtree: true, attributes: true, attributeFilter: ['class'] });
  update();
  return () => {
    styleBar.removeEventListener('focusin', update);
    styleBar.removeEventListener('focusout', onFocusOut);
    observer?.disconnect();
    styleBar.classList.remove(STYLE_BAR_PINNED_CLASS);
  };
}
