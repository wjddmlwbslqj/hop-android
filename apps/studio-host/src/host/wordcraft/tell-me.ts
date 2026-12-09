import type { CommandDef, CommandDispatcher, CommandRegistry, EditorContext } from '@/upstream/commands';
import type { EventBus } from '@/upstream/core';
import { t } from '../../hop-i18n';
import { APP_MODE_CHANGED_EVENT, getAppMode as readAppMode, type AppMode } from '../bridges/app-mode';
import { collectPaletteEntries } from './tell-me-entries';
import { restoreFocus, settleFocus } from './tell-me-focus';
import { loadRecentTellMeIds, recordRecentTellMeId } from './tell-me-model';
import type { ModeActionProvider, PaletteEntry } from './tell-me-modes';
import { TELL_ME_REQUEST_EVENT } from './tell-me-request';
import { createPaletteSession, type PaletteSession } from './tell-me-session';

export const TELL_ME_OPEN_EVENT = 'hop-tell-me-open';

export const tellMeCommand: CommandDef = {
  id: 'tools:tell-me',
  label: t('hop.tellMe.commandLabel'),
  shortcutLabel: 'Ctrl+K',
  execute(services) {
    services.eventBus.emit(TELL_ME_OPEN_EVENT);
  },
};

export interface TellMeOptions {
  registry: CommandRegistry;
  dispatcher: CommandDispatcher;
  eventBus: EventBus;
  getContext: () => EditorContext;
  /** Workspace on screen, read each time the palette opens. Default: the `#studio-root[data-app-mode]` attribute. */
  getAppMode?: () => AppMode;
  /** Sheet and slide action providers; the hosts they read are created after this mount, so they are read lazily. */
  providers?: readonly ModeActionProvider[];
}

export interface TellMeController {
  isOpen(): boolean;
  open(): void;
  close(): void;
  destroy(): void;
}

interface RunDeps {
  mode: AppMode;
  provider: ModeActionProvider | undefined;
  dispatcher: CommandDispatcher;
  getMode: () => AppMode;
  closeAndRestore: (mode: AppMode) => void;
}

/** Records the pick, closes the palette (focus back to the workspace) and runs it: provider rows over the event bus. */
function runPaletteEntry(entry: PaletteEntry, deps: RunDeps): void {
  if (!entry.enabled) return;
  recordRecentTellMeId(entry.id, deps.mode);
  deps.closeAndRestore(deps.mode);
  if (entry.source === 'provider' && deps.provider) deps.provider.run(entry.id);
  else deps.dispatcher.dispatch(entry.id);
  settleFocus(deps.getMode());
}

/** The command (event bus) and the button/other-module request (window event) both open the palette. */
function listenForOpen(eventBus: EventBus, open: () => void): () => void {
  const unsub = eventBus.on(TELL_ME_OPEN_EVENT, open);
  window.addEventListener(TELL_ME_REQUEST_EVENT, open);
  return () => {
    unsub?.();
    window.removeEventListener(TELL_ME_REQUEST_EVENT, open);
  };
}

export function mountTellMe(options: TellMeOptions): TellMeController {
  const { registry, dispatcher, eventBus, getContext } = options;
  const getMode = options.getAppMode ?? (() => readAppMode());
  const providers = options.providers ?? [];
  let session: PaletteSession | null = null;
  let returnFocusTo: Element | null = null;
  let openedMode: AppMode | null = null;

  const close = () => {
    if (!session) return;
    session.dispose();
    session.backdrop.remove();
    session = null;
  };

  /** Closes the palette and hands the focus back (workspaces only: the document palette never did). */
  const closeAndRestore = (mode: AppMode) => {
    close();
    restoreFocus(mode, returnFocusTo);
    returnFocusTo = null;
  };

  const open = () => {
    const mode = getMode();
    openedMode = mode;
    // Opening it again (Ctrl+K twice, a button while it is open) keeps the element the FIRST opening came from.
    const priorFocus = session ? returnFocusTo : document.activeElement;
    close();
    returnFocusTo = priorFocus;
    const { entries, provider } = collectPaletteEntries({ registry, getContext, providers }, mode);
    session = createPaletteSession({
      mode,
      entries,
      recentIds: () => loadRecentTellMeIds(mode),
      onRun: (entry) => {
        if (getMode() !== mode) return close();
        runPaletteEntry(entry, { mode, provider, dispatcher, getMode, closeAndRestore });
      },
      onDismiss: () => closeAndRestore(mode),
    });
    document.body.appendChild(session.backdrop);
    session.focusInput();
  };

  const stopListening = listenForOpen(eventBus, open);
  // A palette built for one workspace must not outlive it: its rows would act on a hidden workspace.
  const onModeChange = () => {
    if (session && getMode() !== openedMode) close();
  };
  window.addEventListener(APP_MODE_CHANGED_EVENT, onModeChange);
  return {
    isOpen: () => session !== null,
    open,
    close,
    destroy() {
      stopListening();
      window.removeEventListener(APP_MODE_CHANGED_EVENT, onModeChange);
      close();
    },
  };
}
