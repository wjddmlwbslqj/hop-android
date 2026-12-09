import type { CommandDispatcher } from '@/upstream/commands';
import type { CharProperties, EventBus } from '@/upstream/core';
import { detectDesktopPlatform } from '../../core/platform';
import { t } from '../../hop-i18n';
import { getAppMode, onAppModeChange } from '../bridges/app-mode';
import type { AndroidImeController } from '../android-ime-surface';
import { shouldShowPill, slidePillReserved, type PillVisibilityInput, type SlidePillHost } from './mobile-pill-core';
import { createSlidePillBar } from './mobile-pill-slide';

export interface MobilePillOptions {
  eventBus: EventBus;
  dispatcher: CommandDispatcher;
  studioRoot?: HTMLElement | null;
  getAndroidIme?: () => AndroidImeController | null;
  /** the slide workspace host: the bar shows the slide actions while HOP Slides is on screen */
  getSlideHost?: () => SlidePillHost | null;
}

export interface MobilePillController {
  element: HTMLElement;
  syncVisibility(hasDocument: boolean): void;
  destroy(): void;
}

interface PillActionDef {
  id: string;
  cmd: string;
  labelKey: Parameters<typeof t>[0];
  icon: string;
  activeKey?: 'bold' | 'italic' | 'underline';
}

const PILL_ACTIONS: readonly PillActionDef[] = [
  { id: 'undo', cmd: 'edit:undo', labelKey: 'command.edit.undo.label', icon: '↶' },
  { id: 'bold', cmd: 'format:bold', labelKey: 'command.format.bold.label', icon: 'B', activeKey: 'bold' },
  { id: 'italic', cmd: 'format:italic', labelKey: 'command.format.italic.label', icon: 'I', activeKey: 'italic' },
  { id: 'underline', cmd: 'format:underline', labelKey: 'command.format.underline.label', icon: 'U', activeKey: 'underline' },
  { id: 'bullet', cmd: 'format:toggle-bullet', labelKey: 'command.format.toggleBullet.registryLabel', icon: '•≡' },
  { id: 'numbering', cmd: 'format:toggle-numbering', labelKey: 'command.format.toggleNumbering.tooltip', icon: '1.' },
  { id: 'headings', cmd: 'view:headings-panel', labelKey: 'hop.headings.title', icon: '📑' },
  { id: 'tell-me', cmd: 'tools:tell-me', labelKey: 'hop.tellMe.title', icon: '🔍' },
];

export function mountMobilePill(options: MobilePillOptions): MobilePillController {
  const { eventBus, dispatcher } = options;
  const studioRoot = options.studioRoot ?? document.getElementById('studio-root');

  const pill = document.createElement('div');
  pill.id = 'hop-mobile-pill';
  pill.className = 'hop-mobile-pill';
  pill.setAttribute('role', 'toolbar');
  pill.setAttribute('aria-label', t('hop.mobilePill.ariaLabel'));
  pill.hidden = true;

  const stateBtns = new Map<string, HTMLButtonElement>();
  let docOpen = false;

  const bindTouchSafeClick = (btn: HTMLButtonElement, fn: () => void) => {
    let handledMouse = false;
    btn.addEventListener('pointerdown', (e) => {
      if (e.pointerType !== 'mouse') e.preventDefault();
    });
    btn.addEventListener('mousedown', (e) => {
      e.preventDefault();
      handledMouse = true;
      fn();
      window.setTimeout(() => { handledMouse = false; }, 250);
    });
    btn.addEventListener('click', (e) => {
      if (handledMouse) {
        handledMouse = false;
        return;
      }
      e.preventDefault();
      fn();
    });
  };

  for (const def of PILL_ACTIONS) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = `hop-mp-btn is-${def.id}`;
    btn.dataset.pillSet = 'doc';
    btn.dataset.cmd = def.cmd;
    btn.textContent = def.icon;
    const label = t(def.labelKey);
    btn.title = label;
    btn.setAttribute('aria-label', label);
    bindTouchSafeClick(btn, () => dispatcher.dispatch(def.cmd, { anchorEl: btn }));
    if (def.activeKey) stateBtns.set(def.activeKey, btn);
    pill.appendChild(btn);
  }

  const kbBtn = document.createElement('button');
  kbBtn.type = 'button';
  kbBtn.className = 'hop-mp-btn is-kbd';
  kbBtn.textContent = '⌨';
  kbBtn.title = t('hop.mobilePill.hideKeyboard');
  kbBtn.setAttribute('aria-label', t('hop.mobilePill.hideKeyboard'));
  bindTouchSafeClick(kbBtn, () => {
    const ime = options.getAndroidIme?.();
    if (ime) {
      ime.surface.blur();
    } else if (document.activeElement instanceof HTMLElement) {
      document.activeElement.blur();
    }
  });
  pill.appendChild(kbBtn);

  const slideBar = createSlidePillBar({
    getHost: () => options.getSlideHost?.() ?? null,
    openTellMe: () => dispatcher.dispatch('tools:tell-me'),
    bindTouchSafeClick,
    onStateChange: () => updatePosition(),
  });
  // the slide set sits before the shared keyboard button
  for (const btn of slideBar.buttons) pill.insertBefore(btn, kbBtn);

  studioRoot?.appendChild(pill);

  const visibilityInput = (): PillVisibilityInput => {
    const mode = getAppMode(studioRoot);
    return {
      mode,
      docOpen,
      slideVisible: mode === 'presentation' && Boolean(options.getSlideHost?.()?.isVisible()),
      platform: detectDesktopPlatform(),
      innerWidth: typeof window !== 'undefined' ? window.innerWidth : 0,
      coarsePointer: typeof window !== 'undefined' && typeof window.matchMedia === 'function' && window.matchMedia('(pointer: coarse)').matches,
      suppressed: mode === 'presentation' && slideBar.suppressed(),
    };
  };

  /** the slide bar scrolls sideways on a phone: edge fades say there is more on that side */
  const syncScrollHints = () => {
    const max = pill.scrollWidth - pill.clientWidth;
    pill.dataset.moreEnd = String(max > 2 && pill.scrollLeft < max - 2);
    pill.dataset.moreStart = String(pill.scrollLeft > 2);
  };
  pill.addEventListener('scroll', syncScrollHints, { passive: true });

  const updatePosition = () => {
    const slides =getAppMode(studioRoot) === 'presentation';
    const input = visibilityInput();
    const shown = shouldShowPill(input);
    pill.hidden = !shown;
    pill.dataset.pillMode = slides ? 'slides' : 'document';
    pill.setAttribute('aria-label', t(slides ? 'hop.mobilePillSlide.ariaLabel' : 'hop.mobilePill.ariaLabel'));
    // HOP Slides reserves the pill's row at the bottom of its workspace (nothing is covered, see mobile-pill-slide.css)
    if (studioRoot) {
      // a suppressed bar (notes focus, open dialog) keeps its row: the canvas must not reflow on every focus (mob-10)
      studioRoot.dataset.slidePill = slidePillReserved(input) ? 'true' : 'false';
      if (shown && slides) studioRoot.style.setProperty('--hop-slide-pill-reserve', `${pill.offsetHeight + 20}px`);
    }
    if (!shown) return;
    if (slides) slideBar.refresh();
    syncScrollHints();
    const vv =typeof window !== 'undefined' ? window.visualViewport : null;
    if (vv) {
      const keyboardInset = Math.max(0, window.innerHeight - (vv.height + vv.offsetTop));
      pill.style.bottom = `${Math.round(keyboardInset + 12)}px`;
    } else {
      pill.style.bottom = '12px';
    }
  };

  const onCharChanged = (raw: unknown) => {
    const props = (raw ?? {}) as Partial<CharProperties>;
    stateBtns.get('bold')?.classList.toggle('is-active', props.bold === true);
    stateBtns.get('italic')?.classList.toggle('is-active', props.italic === true);
    stateBtns.get('underline')?.classList.toggle('is-active', props.underline === true);
  };

  const vv = typeof window !== 'undefined' ? window.visualViewport : null;
  vv?.addEventListener('resize', updatePosition);
  vv?.addEventListener('scroll', updatePosition);
  if (typeof window !== 'undefined') {
    window.addEventListener('resize', updatePosition);
  }

  const unsubs = [
    eventBus.on('cursor-format-changed', onCharChanged),
    eventBus.on('document-view-loaded', () => {
      docOpen = true;
      updatePosition();
    }),
    eventBus.on('tab-activated', () => {
      docOpen = true;
      updatePosition();
    }),
    eventBus.on('document-swapped', () => {
      docOpen = false;
      updatePosition();
    }),
    onAppModeChange(() => updatePosition()),
  ];

  return {
    element: pill,
    syncVisibility(hasDocument: boolean) {
      docOpen = hasDocument;
      updatePosition();
    },
    destroy() {
      vv?.removeEventListener('resize', updatePosition);
      vv?.removeEventListener('scroll', updatePosition);
      if (typeof window !== 'undefined') {
        window.removeEventListener('resize', updatePosition);
      }
      for (const unsub of unsubs) unsub?.();
      slideBar.destroy();
      if (studioRoot) studioRoot.dataset.slidePill = 'false';
      pill.remove();
    },
  };
}
