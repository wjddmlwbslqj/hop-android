import type { CommandDef } from '@/upstream/commands';
import type { CharProperties, EventBus } from '@/upstream/core';
import { MODAL_DIALOG_CLOSED_EVENT, showToast } from '@/upstream/ui';
import { getLocale, t } from '../../hop-i18n';

export interface DeckcraftTheme {
  id: string;
  nameKo: string;
  nameEn: string;
  headingFont: string;
  bodyFont: string;
  accent: string;
  accent2: string;
  textColor: string;
  surfaceTint: string;
}

export const DECKCRAFT_THEMES: readonly DeckcraftTheme[] = [
  {
    id: 'deckcraft-classic',
    nameKo: '데크크래프트 클래식',
    nameEn: 'DeckCraft Classic',
    headingFont: '맑은 고딕',
    bodyFont: '맑은 고딕',
    accent: '#2B579A',
    accent2: '#4472C4',
    textColor: '#1E293B',
    surfaceTint: '#FFFFFF',
  },
  {
    id: 'northern-lights',
    nameKo: '노던 라이츠',
    nameEn: 'Northern Lights',
    headingFont: '나눔고딕',
    bodyFont: '맑은 고딕',
    accent: '#0F766E',
    accent2: '#0284C7',
    textColor: '#0F172A',
    surfaceTint: '#F4FBFA',
  },
  {
    id: 'editorial-ink',
    nameKo: '에디토리얼 잉크',
    nameEn: 'Editorial Ink',
    headingFont: '바탕',
    bodyFont: '나눔고딕',
    accent: '#7C2D12',
    accent2: '#B45309',
    textColor: '#1C1917',
    surfaceTint: '#FFFBF5',
  },
  {
    id: 'executive-navy',
    nameKo: '이그제큐티브 네이비',
    nameEn: 'Executive Navy',
    headingFont: 'Calibri',
    bodyFont: '맑은 고딕',
    accent: '#1B365D',
    accent2: '#3B82F6',
    textColor: '#111827',
    surfaceTint: '#F8FAFC',
  },
  {
    id: 'forest-slate',
    nameKo: '포레스트 슬레이트',
    nameEn: 'Forest Slate',
    headingFont: '돋움',
    bodyFont: '맑은 고딕',
    accent: '#107C41',
    accent2: '#059669',
    textColor: '#14261C',
    surfaceTint: '#F5FAF7',
  },
  {
    id: 'sunset-warm',
    nameKo: '선셋 웜',
    nameEn: 'Sunset Warm',
    headingFont: '나눔고딕',
    bodyFont: '맑은 고딕',
    accent: '#C2410C',
    accent2: '#DB2777',
    textColor: '#292524',
    surfaceTint: '#FFF7F4',
  },
  {
    id: 'minimal-mono',
    nameKo: '미니멀 모노',
    nameEn: 'Minimal Mono',
    headingFont: 'Arial',
    bodyFont: 'Calibri',
    accent: '#18181B',
    accent2: '#52525B',
    textColor: '#09090B',
    surfaceTint: '#FAFAFA',
  },
  {
    id: 'korean-hanji',
    nameKo: '전통 한지 · 먹',
    nameEn: 'Korean Hanji',
    headingFont: '바탕',
    bodyFont: '바탕',
    accent: '#6D28D9',
    accent2: '#9333EA',
    textColor: '#27201C',
    surfaceTint: '#FCF9F2',
  },
];

export const OPEN_DECKCRAFT_THEMES_EVENT = 'hop-open-deckcraft-themes';

export const designThemesCommand: CommandDef = {
  id: 'design:themes',
  label: t('hop.deck.themesTitle'),
  canExecute: (ctx) => ctx.hasDocument,
  execute(services) {
    services.eventBus.emit(OPEN_DECKCRAFT_THEMES_EVENT);
  },
};

export interface DeckcraftThemesOptions {
  eventBus: EventBus;
  wasm: {
    findOrCreateFontId?: (family: string) => number;
  };
  studioRoot?: HTMLElement | null;
}

export interface DeckcraftThemesController {
  open(): void;
  close(): void;
  applyTheme(themeId: string): void;
  resetTheme(): void;
  getActiveThemeId(): string | null;
  destroy(): void;
}

export function mountDeckcraftThemes(options: DeckcraftThemesOptions): DeckcraftThemesController {
  const studioRoot = options.studioRoot ?? (typeof document !== 'undefined' ? document.getElementById('studio-root') : null);
  let backdropEl: HTMLDivElement | null = null;
  let activeThemeId: string | null = null;
  let onDocKey: ((e: KeyboardEvent) => void) | null = null;

  const close = () => {
    if (onDocKey) {
      document.removeEventListener('keydown', onDocKey);
      onDocKey = null;
    }
    if (backdropEl) {
      backdropEl.remove();
      backdropEl = null;
      document.dispatchEvent(new CustomEvent(MODAL_DIALOG_CLOSED_EVENT));
    }
  };

  const applyTheme = (themeId: string) => {
    const theme = DECKCRAFT_THEMES.find((item) => item.id === themeId);
    if (!theme) return;
    activeThemeId = theme.id;
    if (studioRoot) {
      studioRoot.style.setProperty('--hop-page-theme-tint', theme.surfaceTint);
      studioRoot.dataset.deckTheme = theme.id;
    }
    const payload: Partial<CharProperties> = {
      textColor: theme.textColor,
      fontFamily: theme.bodyFont,
    };
    const fontId = options.wasm.findOrCreateFontId?.(theme.bodyFont);
    if (typeof fontId === 'number' && fontId >= 0) payload.fontId = fontId;
    options.eventBus.emit('format-char', payload as CharProperties);
    showToast({
      message: t('hop.deck.themeApplied', {
        name: getLocale() === 'en' ? theme.nameEn : theme.nameKo,
      }),
    });
    close();
  };

  const resetTheme = () => {
    activeThemeId = null;
    if (studioRoot) {
      studioRoot.style.removeProperty('--hop-page-theme-tint');
      delete studioRoot.dataset.deckTheme;
    }
    const payload: Partial<CharProperties> = {
      textColor: '#000000',
      fontFamily: '맑은 고딕',
    };
    const fontId = options.wasm.findOrCreateFontId?.('맑은 고딕');
    if (typeof fontId === 'number' && fontId >= 0) payload.fontId = fontId;
    options.eventBus.emit('format-char', payload as CharProperties);
    showToast({ message: t('hop.deck.themeResetDone') });
    close();
  };

  const open = () => {
    if (typeof document === 'undefined') return;
    close();

    const backdrop = document.createElement('div');
    backdrop.id = 'hop-theme-backdrop';
    backdrop.className = 'hop-dc-backdrop';
    backdrop.addEventListener('click', (e) => {
      if (e.target === backdrop) close();
    });

    const dialog = document.createElement('div');
    dialog.id = 'hop-theme-dialog';
    dialog.className = 'hop-dc-dialog';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');
    dialog.setAttribute('aria-label', t('hop.deck.themesTitle'));

    const header = document.createElement('div');
    header.className = 'hop-dc-header';
    const titleEl = document.createElement('h2');
    titleEl.textContent = t('hop.deck.themesTitle');
    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.className = 'hop-dc-close';
    closeBtn.textContent = '×';
    closeBtn.setAttribute('aria-label', t('hop.common.close'));
    closeBtn.addEventListener('click', close);
    header.append(titleEl, closeBtn);

    const grid = document.createElement('div');
    grid.className = 'hop-theme-grid';
    const isEn = getLocale() === 'en';
    for (const theme of DECKCRAFT_THEMES) {
      const card = document.createElement('button');
      card.type = 'button';
      card.className = `hop-theme-card${activeThemeId === theme.id ? ' is-selected' : ''}`;
      card.dataset.themeId = theme.id;

      const swatch = document.createElement('div');
      swatch.className = 'hop-theme-swatch';
      swatch.style.background = theme.surfaceTint;
      swatch.style.borderColor = theme.accent;

      const bar = document.createElement('span');
      bar.className = 'hop-theme-swatch-bar';
      bar.style.background = `linear-gradient(90deg, ${theme.accent}, ${theme.accent2})`;

      const sample = document.createElement('span');
      sample.className = 'hop-theme-swatch-aa';
      sample.style.color = theme.textColor;
      sample.textContent = '가 Aa';
      swatch.append(bar, sample);

      const label = document.createElement('span');
      label.className = 'hop-theme-label';
      label.textContent = isEn ? theme.nameEn : theme.nameKo;

      const meta = document.createElement('span');
      meta.className = 'hop-theme-meta';
      meta.textContent = `${theme.headingFont} / ${theme.bodyFont}`;

      card.append(swatch, label, meta);
      card.addEventListener('click', () => applyTheme(theme.id));
      grid.appendChild(card);
    }

    const footer = document.createElement('div');
    footer.className = 'hop-dc-footer';
    const resetBtn = document.createElement('button');
    resetBtn.type = 'button';
    resetBtn.className = 'hop-dc-btn';
    resetBtn.textContent = t('hop.deck.resetTheme');
    resetBtn.addEventListener('click', resetTheme);
    const doneBtn = document.createElement('button');
    doneBtn.type = 'button';
    doneBtn.className = 'hop-dc-btn is-primary';
    doneBtn.textContent = t('hop.common.close');
    doneBtn.addEventListener('click', close);
    footer.append(resetBtn, doneBtn);

    dialog.append(header, grid, footer);
    backdrop.appendChild(dialog);
    document.body.appendChild(backdrop);
    backdropEl = backdrop;

    onDocKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        close();
      }
    };
    document.addEventListener('keydown', onDocKey);
  };

  const unsub = options.eventBus.on(OPEN_DECKCRAFT_THEMES_EVENT, () => open()) as unknown as (() => void) | undefined;

  return {
    open,
    close,
    applyTheme,
    resetTheme,
    getActiveThemeId: () => activeThemeId,
    destroy() {
      close();
      if (typeof unsub === 'function') unsub();
    },
  };
}
