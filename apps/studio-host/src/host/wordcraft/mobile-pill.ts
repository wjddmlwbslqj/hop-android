import type { CommandDispatcher } from '@/upstream/commands';
import type { CharProperties, EventBus } from '@/upstream/core';
import { detectDesktopPlatform } from '../../core/platform';
import { t } from '../../hop-i18n';
import type { AndroidImeController } from '../android-ime-surface';

export interface MobilePillOptions {
  eventBus: EventBus;
  dispatcher: CommandDispatcher;
  studioRoot?: HTMLElement | null;
  getAndroidIme?: () => AndroidImeController | null;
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

  studioRoot?.appendChild(pill);

  const shouldDisplay = (): boolean => {
    if (!docOpen) return false;
    const platform = detectDesktopPlatform();
    if (platform === 'android' || platform === 'ios') return true;
    return typeof window !== 'undefined' && window.innerWidth <= 820;
  };

  const updatePosition = () => {
    const shown = shouldDisplay();
    pill.hidden = !shown;
    if (!shown) return;
    const vv = typeof window !== 'undefined' ? window.visualViewport : null;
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
      pill.remove();
    },
  };
}
