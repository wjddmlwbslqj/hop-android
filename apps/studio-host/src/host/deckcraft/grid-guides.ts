import type { CommandDef } from '@/upstream/commands';
import type { EventBus } from '@/upstream/core';
import { t } from '../../hop-i18n';

export const TOGGLE_GRID_GUIDES_EVENT = 'hop-toggle-grid-guides';

export const GRID_SPACINGS_PX = [30, 60, 90] as const;

export const gridGuidesCommand: CommandDef = {
  id: 'view:grid-guides',
  label: t('hop.deck.gridGuides'),
  execute(services) {
    services.eventBus.emit(TOGGLE_GRID_GUIDES_EVENT);
  },
};

export interface GridGuidesOptions {
  eventBus: EventBus;
  editorArea?: HTMLElement | null;
}

export interface GridGuidesController {
  element: HTMLElement;
  isEnabled(): boolean;
  toggle(force?: boolean): void;
  cycleSpacing(): void;
  destroy(): void;
}

export function mountGridGuides(options: GridGuidesOptions): GridGuidesController {
  const editorArea =
    options.editorArea ??
    (typeof document !== 'undefined' ? document.getElementById('editor-area') : null);
  let enabled = false;
  let spacingIndex = 1;

  const overlay = document.createElement('div');
  overlay.id = 'hop-grid-guides-overlay';
  overlay.className = 'hop-grid-guides-overlay';
  overlay.hidden = true;
  overlay.setAttribute('aria-hidden', 'true');

  const hGuide = document.createElement('div');
  hGuide.className = 'hop-guide-line is-horizontal';
  const vGuide = document.createElement('div');
  vGuide.className = 'hop-guide-line is-vertical';
  overlay.append(hGuide, vGuide);
  editorArea?.appendChild(overlay);

  const applySpacing = () => {
    const px = GRID_SPACINGS_PX[spacingIndex % GRID_SPACINGS_PX.length];
    overlay.style.setProperty('--hop-grid-step', `${px}px`);
    overlay.dataset.spacing = String(px);
  };
  applySpacing();

  const toggle = (force?: boolean) => {
    enabled = typeof force === 'boolean' ? force : !enabled;
    overlay.hidden = !enabled;
    if (typeof document !== 'undefined') {
      document.querySelectorAll('[data-cmd="view:grid-guides"]').forEach((el) => {
        el.classList.toggle('is-active', enabled);
      });
    }
  };

  const cycleSpacing = () => {
    spacingIndex = (spacingIndex + 1) % GRID_SPACINGS_PX.length;
    applySpacing();
  };

  const unsub = options.eventBus.on(TOGGLE_GRID_GUIDES_EVENT, () => toggle()) as unknown as (() => void) | undefined;

  return {
    element: overlay,
    isEnabled: () => enabled,
    toggle,
    cycleSpacing,
    destroy() {
      if (typeof unsub === 'function') unsub();
      overlay.remove();
    },
  };
}
