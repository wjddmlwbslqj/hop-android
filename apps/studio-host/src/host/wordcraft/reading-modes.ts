import type { CommandDef } from '@/upstream/commands';
import type { EventBus } from '@/upstream/core';
import { t } from '../../hop-i18n';
import { getAppMode, onAppModeChange } from '../bridges/app-mode';
import { emitToolCommand, toolCanExecute } from '../bridges/tools-router';
import { reportDocumentViewState } from '../bridges/tools-menu-sync';

export const DARK_PAGES_TOGGLE_EVENT = 'hop-dark-pages-toggle';
export const FOCUS_MODE_TOGGLE_EVENT = 'hop-focus-mode-toggle';
const DARK_PAGES_STORAGE_KEY = 'hop.view.darkPages';

export const readingModeCommands: CommandDef[] = [
  {
    id: 'view:dark-pages',
    label: t('hop.view.darkPages'),
    canExecute: (ctx) => toolCanExecute(ctx.hasDocument),
    execute(services) {
      emitToolCommand(services.eventBus, 'view:dark-pages', DARK_PAGES_TOGGLE_EVENT);
    },
  },
  {
    id: 'view:focus-mode',
    label: t('hop.view.focusMode'),
    canExecute: (ctx) => toolCanExecute(ctx.hasDocument),
    execute(services) {
      emitToolCommand(services.eventBus, 'view:focus-mode', FOCUS_MODE_TOGGLE_EVENT);
    },
  },
];

export interface ReadingModesOptions {
  eventBus: EventBus;
  studioRoot?: HTMLElement | null;
}

export interface ReadingModesController {
  isDarkPages(): boolean;
  setDarkPages(enabled: boolean): void;
  isFocusMode(): boolean;
  setFocusMode(enabled: boolean): void;
  destroy(): void;
}

function readDarkPagesPref(): boolean {
  try {
    return globalThis.localStorage?.getItem(DARK_PAGES_STORAGE_KEY) === 'true';
  } catch {
    return false;
  }
}

function writeDarkPagesPref(val: boolean): void {
  try {
    globalThis.localStorage?.setItem(DARK_PAGES_STORAGE_KEY, String(val));
  } catch {
    // Ignore storage failures.
  }
}

export function mountReadingModes(options: ReadingModesOptions): ReadingModesController {
  const { eventBus } = options;
  const studioRoot = options.studioRoot ?? document.getElementById('studio-root');
  let darkPages = readDarkPagesPref();
  let focusMode = false;

  let exitBtn: HTMLButtonElement | null = null;
  if (studioRoot) {
    exitBtn = document.createElement('button');
    exitBtn.id = 'hop-focus-exit';
    exitBtn.type = 'button';
    exitBtn.className = 'hop-focus-exit';
    exitBtn.textContent = t('hop.view.exitFocusMode');
    exitBtn.hidden = true;
    exitBtn.addEventListener('click', () => setFocusMode(false));
    studioRoot.appendChild(exitBtn);
  }

  /** The check marks show the workspace on screen: the document's state is reported, the router paints it. */
  const syncMenuCheckState = () => reportDocumentViewState({ dark: darkPages, focus: focusMode });

  const setDarkPages = (enabled: boolean) => {
    darkPages = enabled;
    writeDarkPagesPref(enabled);
    if (studioRoot) studioRoot.dataset.darkPages = String(enabled);
    syncMenuCheckState();
  };

  const setFocusMode = (enabled: boolean) => {
    focusMode = enabled;
    if (studioRoot) studioRoot.dataset.focusMode = String(enabled);
    if (exitBtn) exitBtn.hidden = !enabled;
    syncMenuCheckState();
  };

  setDarkPages(darkPages);
  setFocusMode(false);

  const onKeyDown = (e: KeyboardEvent) => {
    // The sheet and slide workspaces own Esc while they are on screen (their own focus modes).
    if (focusMode && e.key === 'Escape' && getAppMode() === 'document') {
      setFocusMode(false);
    }
  };
  document.addEventListener('keydown', onKeyDown);

  const unsubs = [
    eventBus.on(DARK_PAGES_TOGGLE_EVENT, () => setDarkPages(!darkPages)),
    eventBus.on(FOCUS_MODE_TOGGLE_EVENT, () => setFocusMode(!focusMode)),
    eventBus.on('document-swapped', () => {
      if (focusMode) setFocusMode(false);
    }),
    // Leaving the document workspace ends its focus mode (the hidden menu bar would strand the user).
    onAppModeChange((change) => {
      if (focusMode && change.mode !== 'document') setFocusMode(false);
    }),
  ];

  return {
    isDarkPages: () => darkPages,
    setDarkPages,
    isFocusMode: () => focusMode,
    setFocusMode,
    destroy() {
      document.removeEventListener('keydown', onKeyDown);
      for (const unsub of unsubs) unsub?.();
      exitBtn?.remove();
    },
  };
}
