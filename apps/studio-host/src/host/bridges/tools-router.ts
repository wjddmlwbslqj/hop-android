/**
 * Which workspace answers the four "tools" commands that used to be document-only:
 * `tools:word-count`, `tools:read-aloud`, `view:dark-pages` and `view:focus-mode`.
 *
 * The decision is a pure table (`routeToolCommand`). The registry commands (word-count.ts, read-aloud.ts,
 * reading-modes.ts) ask it at execute time: in the document workspace the legacy event still fires (Hangul and Word
 * behave exactly as before); in the sheet and slide workspaces the command is forwarded as `hop-tools-route` and
 * `tools-menu-sync.ts` runs the workspace's own command. The command layer never imports a workspace host.
 *
 * Everything here is free of DOM and hosts so the whole table is covered by node tests.
 */
import { getAppMode, type AppMode } from './app-mode';

export const TOOL_COMMAND_IDS = ['tools:word-count', 'tools:read-aloud', 'view:dark-pages', 'view:focus-mode'] as const;
export type ToolCommandId = (typeof TOOL_COMMAND_IDS)[number];

export type ToolAction = 'stats' | 'read-aloud' | 'dark' | 'focus';
export type WorkspaceMode = Exclude<AppMode, 'document'>;

/** Event the command layer emits for a non-document workspace (payload: `ToolRoute`). */
export const TOOLS_ROUTE_EVENT = 'hop-tools-route';

const ACTION_OF: Readonly<Record<ToolCommandId, ToolAction>> = {
  'tools:word-count': 'stats',
  'tools:read-aloud': 'read-aloud',
  'view:dark-pages': 'dark',
  'view:focus-mode': 'focus',
};

/** The workspace commands (`sheet:*` / `slide:*`) behind each action; read aloud also needs the stop command. */
const WORKSPACE_COMMANDS: Readonly<Record<WorkspaceMode, Readonly<Record<ToolAction, { run: string; stop?: string }>>>> = {
  spreadsheet: {
    stats: { run: 'sheet:stats' },
    'read-aloud': { run: 'sheet:read-aloud', stop: 'sheet:stop-read-aloud' },
    dark: { run: 'sheet:dark-mode' },
    focus: { run: 'sheet:focus-mode' },
  },
  presentation: {
    stats: { run: 'slide:stats' },
    'read-aloud': { run: 'slide:read-aloud', stop: 'slide:stop-read-aloud' },
    dark: { run: 'slide:dark-mode' },
    focus: { run: 'slide:focus-mode' },
  },
};

export type ToolRoute =
  | { target: 'document'; commandId: ToolCommandId; action: ToolAction }
  | { target: WorkspaceMode; commandId: ToolCommandId; action: ToolAction; run: string; stop?: string };

export function isToolCommandId(id: unknown): id is ToolCommandId {
  return typeof id === 'string' && (TOOL_COMMAND_IDS as readonly string[]).includes(id);
}

/** Pure decision: where does `commandId` go while `appMode` is on screen? null for any other command. */
export function routeToolCommand(commandId: string, appMode: AppMode): ToolRoute | null {
  if (!isToolCommandId(commandId)) return null;
  const action = ACTION_OF[commandId];
  if (appMode === 'document') return { target: 'document', commandId, action };
  const { run, stop } = WORKSPACE_COMMANDS[appMode][action];
  return stop === undefined ? { target: appMode, commandId, action, run } : { target: appMode, commandId, action, run, stop };
}

/** What the workspace runs: read aloud is a toggle, so while it is reading the same command stops it. */
export function workspaceCommandFor(route: Extract<ToolRoute, { run: string }>, readingAloud: boolean): string {
  return readingAloud && route.stop ? route.stop : route.run;
}

/**
 * `canExecute` of the four commands: the document workspace needs an open document (unchanged), the sheet and slide
 * workspaces are always ready. Never reads the document context in a workspace: a hidden document has no say.
 */
export function toolCanExecute(hasDocument: boolean, appMode: AppMode = getAppMode()): boolean {
  return appMode === 'document' ? hasDocument : true;
}

export interface ToolEventBus {
  emit(event: string, ...args: unknown[]): void;
}

/**
 * `execute` of the four commands. Document: the legacy event (`documentEvent`) exactly as before. Workspaces: one
 * `hop-tools-route` event carrying the route.
 */
export function emitToolCommand(
  bus: ToolEventBus,
  commandId: ToolCommandId,
  documentEvent: string,
  appMode: AppMode = getAppMode(),
): ToolRoute {
  const route = routeToolCommand(commandId, appMode) as ToolRoute;
  if (route.target === 'document') bus.emit(documentEvent);
  else bus.emit(TOOLS_ROUTE_EVENT, route);
  return route;
}

export interface ViewState {
  dark: boolean;
  focus: boolean;
}

export type ViewStates = Readonly<Record<AppMode, ViewState>>;

export const NO_VIEW_STATE: ViewState = { dark: false, focus: false };

/** Menu check marks and ribbon toggles show the state of the workspace on screen, never another one's. */
export function activeViewState(appMode: AppMode, states: Partial<ViewStates>): ViewState {
  return states[appMode] ?? NO_VIEW_STATE;
}
