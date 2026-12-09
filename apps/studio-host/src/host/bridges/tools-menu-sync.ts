/**
 * DOM side of the tools router (`tools-router.ts`):
 *
 *  - runs the workspace command a `hop-tools-route` event names (sheet: `runCommand`, slides: `runSlideCommand`);
 *  - keeps the check marks / toggle states of `[data-cmd="view:dark-pages"]` and `[data-cmd="view:focus-mode"]` in
 *    step with the workspace that is ON SCREEN. Each workspace keeps its own dark / focus state; the document's state
 *    is reported by `reading-modes.ts` through `reportDocumentViewState`, the sheet and slide hosts are observed here.
 *
 * Hosts are read through lazy getters (they are assigned after the command layer is built) and through the small
 * structural types below, so nothing here imports a host module.
 */
import { runSlideCommand } from '../../presentation/slide-command-ids';
import type { SlideHostCommandId } from '../../presentation/ui/slide-host-types';
import { getAppMode, onAppModeChange, type AppMode } from './app-mode';
import {
  TOOLS_ROUTE_EVENT,
  activeViewState,
  workspaceCommandFor,
  type ToolRoute,
  type ViewState,
  type ViewStates,
} from './tools-router';

export interface ToolsViewHost {
  isDarkMode(): boolean;
  isFocusMode(): boolean;
  onViewModeChange(listener: (state: ViewState) => void): () => void;
}

export interface ToolsSheetHost extends ToolsViewHost {
  runCommand(id: string): boolean;
  getReadAloudState(): { visible: boolean };
}

export interface ToolsSlideHost extends ToolsViewHost {
  runCommand(id: SlideHostCommandId, arg?: string | number): boolean;
  getReadAloudState(): { visible: boolean };
}

export interface ToolsRouterOptions {
  eventBus: { on(event: string, handler: (...args: unknown[]) => void): (() => void) | void };
  getSheetHost(): ToolsSheetHost | null | undefined;
  getSlideHost(): ToolsSlideHost | null | undefined;
}

export interface ToolsRouterHandle {
  dispose(): void;
}

const NONE: ViewState = { dark: false, focus: false };
const states: Record<AppMode, ViewState> = { document: NONE, spreadsheet: NONE, presentation: NONE };

function sameState(a: ViewState, b: ViewState): boolean {
  return a.dark === b.dark && a.focus === b.focus;
}

/** Writes the active workspace's state onto every menu item / button that carries the two commands. */
export function applyActiveViewState(appMode: AppMode = getAppMode()): void {
  if (typeof document === 'undefined') return;
  const active = activeViewState(appMode, states as ViewStates);
  const mark = (selector: string, on: boolean) => {
    document.querySelectorAll(selector).forEach((el) => {
      el.classList.toggle('is-active', on);
      el.setAttribute('aria-checked', String(on));
    });
  };
  mark('[data-cmd="view:dark-pages"]', active.dark);
  mark('[data-cmd="view:focus-mode"]', active.focus);
}

function remember(mode: AppMode, state: ViewState): void {
  if (sameState(states[mode], state)) return;
  states[mode] = { dark: state.dark, focus: state.focus };
  applyActiveViewState();
}

/** The document workspace's own dark-pages / focus state (called by `reading-modes.ts` on every change). */
export function reportDocumentViewState(state: ViewState): void {
  states.document = { dark: state.dark, focus: state.focus };
  applyActiveViewState();
}

/** Test helper: forget every remembered state. */
export function resetToolsViewStatesForTests(): void {
  states.document = NONE;
  states.spreadsheet = NONE;
  states.presentation = NONE;
}

export function readToolsViewStateForTests(mode: AppMode): ViewState {
  return states[mode];
}

export function mountToolsRouter(options: ToolsRouterOptions): ToolsRouterHandle {
  const unsubscribers: Array<() => void> = [];
  const watched = new Set<ToolsViewHost>();

  const watch = (mode: AppMode, host: ToolsViewHost | null | undefined) => {
    if (!host || watched.has(host)) return;
    watched.add(host);
    remember(mode, { dark: host.isDarkMode(), focus: host.isFocusMode() });
    unsubscribers.push(host.onViewModeChange((state) => remember(mode, state)));
  };
  const watchHosts = () => {
    watch('spreadsheet', options.getSheetHost());
    watch('presentation', options.getSlideHost());
  };

  const run = (route: ToolRoute | null | undefined) => {
    // Anything that is not one of our workspace routes (a document route, a foreign payload) is not ours to run.
    if (!route || (route.target !== 'spreadsheet' && route.target !== 'presentation')) return;
    if (typeof route.run !== 'string') return;
    if (route.target === 'spreadsheet') {
      const host = options.getSheetHost();
      if (host) host.runCommand(workspaceCommandFor(route, host.getReadAloudState().visible));
      return;
    }
    const host = options.getSlideHost();
    if (host) runSlideCommand(host, workspaceCommandFor(route, host.getReadAloudState().visible));
  };

  watchHosts();
  const offRoute = options.eventBus.on(TOOLS_ROUTE_EVENT, (payload) => run(payload as ToolRoute));
  if (offRoute) unsubscribers.push(offRoute);
  unsubscribers.push(
    onAppModeChange(() => {
      watchHosts();
      applyActiveViewState();
    }),
  );
  applyActiveViewState();

  return {
    dispose() {
      for (const off of unsubscribers.splice(0)) off();
      watched.clear();
    },
  };
}
