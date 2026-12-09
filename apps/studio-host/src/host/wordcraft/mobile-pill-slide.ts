/**
 * Slide set of the mobile action bar: the buttons, their pressed / enabled state and the typing contexts that hide the
 * bar. The pill itself (positioning, document set, visibility) stays in `mobile-pill.ts`; the rules live in
 * `mobile-pill-core.ts`.
 */
import { t } from '../../hop-i18n';
import {
  buildSlidePillActions,
  SLIDE_PILL_ACTIONS,
  slidePillSuppressed,
  type SlidePillActionDeps,
  type SlidePillHost,
} from './mobile-pill-core';
import { isSlideModalOpen } from '../../presentation/ui/slide-key-guard';

export interface SlidePillBarOptions {
  getHost(): SlidePillHost | null;
  openTellMe(): boolean | void;
  /** the pill's click binding: fires on press without moving focus out of the inline text editor */
  bindTouchSafeClick(btn: HTMLButtonElement, fn: () => void): void;
  /** called when the host state changed (the pill re-evaluates visibility) */
  onStateChange(): void;
}

export interface SlidePillBar {
  buttons: HTMLButtonElement[];
  refresh(): void;
  /** a typing context of the slide workspace owns the keyboard */
  suppressed(): boolean;
  destroy(): void;
}

const TEXT_ENTRY = 'input, textarea, select, [contenteditable=""], [contenteditable="true"], [role="textbox"]';

function isTextEntry(el: Element | null): boolean {
  return Boolean(el && el.matches(TEXT_ENTRY));
}

export function createSlidePillBar(options: SlidePillBarOptions): SlidePillBar {
  const deps: SlidePillActionDeps = { openTellMe: options.openTellMe };
  const byId = new Map<string, HTMLButtonElement>();

  const actionsFor = (host: SlidePillHost) => buildSlidePillActions(host, deps);

  const buttons = SLIDE_PILL_ACTIONS.map((def) => {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = `hop-mp-btn is-slide-${def.id}`;
    btn.dataset.pillSet = 'slides';
    btn.dataset.pillAction = def.id;
    btn.textContent = def.icon;
    const label = t(def.labelKey);
    btn.title = label;
    btn.setAttribute('aria-label', label);
    if (def.pressed) btn.setAttribute('aria-pressed', 'false');
    options.bindTouchSafeClick(btn, () => {
      const host = options.getHost();
      if (!host || btn.disabled) return;
      actionsFor(host).find((a) => a.id === def.id)?.run();
      refresh();
    });
    byId.set(def.id, btn);
    return btn;
  });

  let unsubscribe: (() => void) | null = null;
  let subscribedTo: SlidePillHost | null = null;

  function refresh() {
    const host = options.getHost();
    if (host !== subscribedTo) {
      unsubscribe?.();
      subscribedTo = host;
      unsubscribe = host ? host.onChange(() => { refresh(); options.onStateChange(); }) : null;
    }
    if (!host) return;
    for (const action of actionsFor(host)) {
      const btn = byId.get(action.id);
      if (!btn) continue;
      const { pressed, enabled } = action.state();
      btn.disabled = !enabled;
      if (action.pressed) {
        btn.classList.toggle('is-active', pressed);
        btn.setAttribute('aria-pressed', String(pressed));
      }
    }
  }

  const suppressed = (): boolean => {
    const active = document.activeElement;
    const entry = isTextEntry(active);
    return slidePillSuppressed({
      focusInSidePane: Boolean(active?.closest('.hop-ts-pane')),
      focusInFindBar: entry && Boolean(active?.closest('.hop-sf-bar')),
      focusInOutline: entry && Boolean(active?.closest('.hop-so-panel')),
      focusInNotes: entry && Boolean(active?.closest('.hop-sl-notes-bar')),
      presenterOpen: Boolean(document.getElementById('hop-slide-presenter')),
      modalOpen: isSlideModalOpen(document),
    });
  };

  const onFocusChange = () => window.setTimeout(options.onStateChange, 0);
  document.addEventListener('focusin', onFocusChange);
  document.addEventListener('focusout', onFocusChange);
  // dialogs are appended to <body>: re-evaluate when one opens or closes, even without a focus change (slide-03)
  const bodyObserver = typeof MutationObserver === 'function' ? new MutationObserver(onFocusChange) : null;
  bodyObserver?.observe(document.body, { childList: true });

  return {
    buttons,
    refresh,
    suppressed,
    destroy() {
      unsubscribe?.();
      document.removeEventListener('focusin', onFocusChange);
      document.removeEventListener('focusout', onFocusChange);
      bodyObserver?.disconnect();
    },
  };
}
