/**
 * Pure decision table for the document-level keydown listener (`setupGlobalShortcuts` in main.ts).
 *
 * The listener used to carry three independent blockers (workspace/side-pane focus, plain text inputs
 * and a per-mode allowlist). They are folded into one function so that features (Tell Me, find/replace,
 * dark/focus toggles) can be switched on per workspace by editing DATA (the `*_ENABLED_MODES` constants
 * below) instead of touching main.ts.
 *
 * Decisions:
 *  - 'run'    -> preventDefault + dispatch the command.
 *  - 'native' -> the focused control / workspace owns the key; do nothing (no preventDefault).
 *  - 'ignore' -> the shortcut is not offered in this mode (or an overlay is open); do nothing.
 *
 * Document mode reproduces the pre-refactor behaviour exactly (see global-shortcut-policy.test.ts,
 * which embeds the legacy algorithm as a reference model).
 */
import type { AppMode } from '../host/bridges/app-mode';

export type ShortcutTargetKind =
  | 'editor-textarea'
  | 'text-input'
  | 'sheet-grid'
  | 'slide-workspace'
  | 'side-pane'
  | 'other';

export type ShortcutDecision = 'run' | 'native' | 'ignore';

export interface ShortcutDecisionInput {
  commandId: string;
  appMode: AppMode;
  targetKind: ShortcutTargetKind;
  /** slideshow overlay, slide sorter or the Tell Me palette is open */
  overlayOpen?: boolean;
}

const ALL_MODES: readonly AppMode[] = ['document', 'spreadsheet', 'presentation'];

/**
 * Tell Me (Ctrl+K / Alt+Q). Every workspace has its own command list (providers + the mode-agnostic registry
 * commands, see host/wordcraft/tell-me-modes.ts), so the shortcut is offered everywhere.
 */
export const TELL_ME_ENABLED_MODES: readonly AppMode[] = ALL_MODES;
/** edit:find / edit:find-replace / edit:find-again hooks. */
export const FIND_REPLACE_ENABLED_MODES: readonly AppMode[] = ['document'];
/** The global tools (dark / focus / word count / read aloud): every workspace answers them (`host/bridges/tools-router.ts`). */
export const READING_MODES_ENABLED_MODES: readonly AppMode[] = ALL_MODES;

/** Workspace switches stay reachable from every workspace (they used to be dropped cross-mode). */
export const MODE_SWITCH_COMMANDS: readonly string[] = ['view:spreadsheet', 'view:presentation'];
export const FIND_REPLACE_COMMANDS: readonly string[] = ['edit:find', 'edit:find-replace', 'edit:find-again'];
/**
 * Workspaces whose find bar owns Ctrl+F / Ctrl+H / F3 itself (slides: `slide-host-tools.ts` on window). The document
 * find commands must never be routed from there, whatever `findReplaceModes` says: they would open the hidden
 * document's find dialog next to the slide find bar.
 */
export const FIND_OWNED_BY_WORKSPACE: readonly AppMode[] = ['presentation'];
export const READING_MODE_COMMANDS: readonly string[] = ['view:dark-pages', 'view:focus-mode', 'tools:word-count', 'tools:read-aloud'];

/** What the rich-text editor's hidden IME textarea may still trigger (document mode). */
export const DOCUMENT_EDITOR_TEXTAREA_SHORTCUTS: ReadonlySet<string> = new Set([
  'tools:tell-me',
  'format:change-case',
  'format:grow-font',
  'format:shrink-font',
]);

/** Commands that may fire while typing in a plain input of a workspace (cell editor, notes textarea). */
export const TYPING_SAFE_COMMANDS: ReadonlySet<string> = new Set(['tools:tell-me']);

/**
 * Overlays that own the keyboard while they are in the DOM: the slideshow, the slide sorter and the Tell Me palette
 * (it runs its own keys; nothing behind it may react, and Ctrl+K must not reopen it from under itself).
 */
export const SHORTCUT_BLOCKING_OVERLAY_IDS: readonly string[] = [
  'hop-slideshow-overlay',
  'hop-slide-sorter',
  'hop-tell-me-backdrop',
  'hop-drive-explorer-backdrop',
  'hop-drive-connect-backdrop',
  'hop-drive-prompt-backdrop',
];

export interface ShortcutPolicyConfig {
  tellMeModes: readonly AppMode[];
  findReplaceModes: readonly AppMode[];
  readingModes: readonly AppMode[];
}

export const DEFAULT_SHORTCUT_POLICY: ShortcutPolicyConfig = {
  tellMeModes: TELL_ME_ENABLED_MODES,
  findReplaceModes: FIND_REPLACE_ENABLED_MODES,
  readingModes: READING_MODES_ENABLED_MODES,
};

/** commandId -> modes in which the command is offered. Built from data; see `DEFAULT_SHORTCUT_POLICY`. */
export function buildCommandModeTable(config: ShortcutPolicyConfig): ReadonlyMap<string, readonly AppMode[]> {
  const table = new Map<string, readonly AppMode[]>();
  for (const id of MODE_SWITCH_COMMANDS) table.set(id, ALL_MODES);
  table.set('tools:tell-me', config.tellMeModes);
  const findModes = config.findReplaceModes.filter((mode) => !FIND_OWNED_BY_WORKSPACE.includes(mode));
  for (const id of FIND_REPLACE_COMMANDS) table.set(id, findModes);
  for (const id of READING_MODE_COMMANDS) table.set(id, config.readingModes);
  return table;
}

const DEFAULT_TABLE = buildCommandModeTable(DEFAULT_SHORTCUT_POLICY);

function tableFor(config: ShortcutPolicyConfig | undefined): ReadonlyMap<string, readonly AppMode[]> {
  return config && config !== DEFAULT_SHORTCUT_POLICY ? buildCommandModeTable(config) : DEFAULT_TABLE;
}

/** Targets that always own their keys regardless of mode. */
function ownsKeys(target: ShortcutTargetKind): boolean {
  return target === 'side-pane';
}

function decideDocument(
  commandId: string,
  target: ShortcutTargetKind,
  table: ReadonlyMap<string, readonly AppMode[]>,
): ShortcutDecision {
  // Legacy: side pane, hidden workspaces and plain inputs swallow every shortcut.
  if (ownsKeys(target) || target === 'slide-workspace' || target === 'text-input') return 'native';
  const modes = table.get(commandId);
  if (modes && !modes.includes('document')) return 'ignore';
  if (target === 'editor-textarea') {
    return DOCUMENT_EDITOR_TEXTAREA_SHORTCUTS.has(commandId) ? 'run' : 'native';
  }
  return 'run';
}

function decideWorkspace(
  commandId: string,
  appMode: AppMode,
  target: ShortcutTargetKind,
  table: ReadonlyMap<string, readonly AppMode[]>,
): ShortcutDecision {
  if (ownsKeys(target) || target === 'editor-textarea') return 'native';
  const modes = table.get(commandId);
  // Workspace modes are allowlist-only: an unknown command is a document command.
  if (!modes || !modes.includes(appMode)) return 'ignore';
  if (target === 'text-input') return TYPING_SAFE_COMMANDS.has(commandId) ? 'run' : 'native';
  return 'run';
}

export function decideGlobalShortcut(
  input: ShortcutDecisionInput,
  config?: ShortcutPolicyConfig,
): ShortcutDecision {
  if (input.overlayOpen) return 'ignore';
  const table = tableFor(config);
  return input.appMode === 'document'
    ? decideDocument(input.commandId, input.targetKind, table)
    : decideWorkspace(input.commandId, input.appMode, input.targetKind, table);
}

/**
 * File shortcuts inside the sheet / slide workspaces (slide-06): Ctrl+S / Ctrl+Shift+S save the workspace's own
 * file, Ctrl+O opens the file picker, Ctrl+N starts a blank workbook / deck. The document commands never run there.
 */
export type WorkspaceFileAction =
  | { kind: 'command'; id: string }
  | { kind: 'open' }
  | { kind: 'new' };

const WORKSPACE_SAVE_COMMAND: Partial<Record<AppMode, string>> = {
  spreadsheet: 'sheet:save-xlsx',
  presentation: 'slide:export-pptx',
};

export function decideWorkspaceFileShortcut(input: ShortcutDecisionInput): WorkspaceFileAction | null {
  const save = WORKSPACE_SAVE_COMMAND[input.appMode];
  if (!save || input.overlayOpen || ownsKeys(input.targetKind)) return null;
  switch (input.commandId) {
    case 'file:save':
    case 'file:save-as':
      return { kind: 'command', id: save };
    case 'file:open':
      return { kind: 'open' };
    case 'file:new-doc':
      return { kind: 'new' };
    default:
      return null;
  }
}

/**
 * Ctrl/Cmd+N has no document binding (Hangul uses Alt+N and Ctrl+N chords stay upstream's), so the workspaces
 * read it themselves: it becomes `file:new-doc` there and nothing in document mode.
 */
export function matchWorkspaceOnlyShortcut(
  event: Pick<KeyboardEvent, 'key' | 'code' | 'ctrlKey' | 'metaKey' | 'shiftKey' | 'altKey'>,
  appMode: AppMode,
): string | null {
  if (appMode === 'document' || event.shiftKey || event.altKey || !(event.ctrlKey || event.metaKey)) return null;
  return event.code === 'KeyN' || event.key.toLowerCase() === 'n' ? 'file:new-doc' : null;
}

/** Minimal element shape so classification is testable without a DOM. */
export interface ShortcutTargetLike {
  tagName?: string;
  isContentEditable?: boolean;
  classList?: { contains(name: string): boolean };
  closest?(selector: string): unknown;
}

const TYPING_TAGS = new Set(['INPUT', 'TEXTAREA', 'SELECT']);

/**
 * Maps the event target to a `ShortcutTargetKind`. Order matters and mirrors the old guards:
 * side pane / presenter first, then the editor IME textarea, then plain typing controls, then
 * the workspaces, then everything else.
 */
export function classifyShortcutTarget(target: unknown): ShortcutTargetKind {
  if (!target || typeof target !== 'object') return 'other';
  const el = target as ShortcutTargetLike;
  const closest = (selector: string) => (typeof el.closest === 'function' ? el.closest(selector) : null);
  if (closest('#hop-table-sheet-pane') || closest('.hop-ts-pane') || closest('.hop-dc-pane') || closest('#hop-slide-presenter')) return 'side-pane';
  const tag = typeof el.tagName === 'string' ? el.tagName.toUpperCase() : '';
  const isTextarea = tag === 'TEXTAREA';
  if (isTextarea && (el.classList?.contains('ime-input') || closest('#scroll-container'))) {
    return 'editor-textarea';
  }
  if (TYPING_TAGS.has(tag) || el.isContentEditable === true) return 'text-input';
  if (closest('#hop-slide-workspace')) return 'slide-workspace';
  if (closest('#hop-sheet-workspace')) return 'sheet-grid';
  return 'other';
}

export function isShortcutOverlayOpen(getById: (id: string) => unknown): boolean {
  return SHORTCUT_BLOCKING_OVERLAY_IDS.some((id) => Boolean(getById(id)));
}
