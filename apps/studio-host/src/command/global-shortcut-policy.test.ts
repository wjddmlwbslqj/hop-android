import { afterEach, describe, expect, it } from 'vitest';
import type { AppMode } from '../host/bridges/app-mode';
import { resetDesktopPlatformOverride } from '../core/platform';
import { defaultShortcuts, matchGlobalShortcut } from './shortcut-map';
import {
  decideWorkspaceFileShortcut,
  matchWorkspaceOnlyShortcut,
  DEFAULT_SHORTCUT_POLICY,
  DOCUMENT_EDITOR_TEXTAREA_SHORTCUTS,
  FIND_REPLACE_ENABLED_MODES,
  READING_MODES_ENABLED_MODES,
  TELL_ME_ENABLED_MODES,
  buildCommandModeTable,
  classifyShortcutTarget,
  decideGlobalShortcut,
  isShortcutOverlayOpen,
  type ShortcutDecision,
  type ShortcutPolicyConfig,
  type ShortcutTargetKind,
} from './global-shortcut-policy';

const MODES: AppMode[] = ['document', 'spreadsheet', 'presentation'];
const GLOBAL_TOOLS = ['tools:word-count', 'tools:read-aloud', 'view:dark-pages', 'view:focus-mode'];
const TARGETS: ShortcutTargetKind[] = [
  'editor-textarea',
  'text-input',
  'sheet-grid',
  'slide-workspace',
  'side-pane',
  'other',
];
const COMMANDS = [
  'tools:tell-me',
  'view:spreadsheet',
  'view:presentation',
  'edit:find',
  'edit:find-replace',
  'edit:find-again',
  'view:dark-pages',
  'view:focus-mode',
  'tools:word-count',
  'tools:read-aloud',
  'format:change-case',
  'format:grow-font',
  'file:save',
  'edit:undo',
];

/** The pre-refactor listener, transcribed literally (guards 3, 4, 6, 7 of main.ts). */
function legacyDecision(commandId: string, appMode: AppMode, kind: ShortcutTargetKind): 'run' | 'blocked' {
  const inBlockedSurface = kind === 'side-pane' || kind === 'slide-workspace';
  if (inBlockedSurface) return 'blocked';
  const isEditorTextarea = kind === 'editor-textarea';
  if (!isEditorTextarea && kind === 'text-input') return 'blocked';
  if (appMode === 'spreadsheet' && commandId !== 'view:spreadsheet') return 'blocked';
  if (appMode === 'presentation' && commandId !== 'view:presentation') return 'blocked';
  if (isEditorTextarea && !DOCUMENT_EDITOR_TEXTAREA_SHORTCUTS.has(commandId)) return 'blocked';
  return 'run';
}

describe('decideGlobalShortcut: document mode reproduces the legacy listener exactly', () => {
  const rows = TARGETS.flatMap((kind) => COMMANDS.map((commandId) => [kind, commandId] as const));
  it.each(rows)('target %s command %s', (kind, commandId) => {
    const legacy = legacyDecision(commandId, 'document', kind);
    const next = decideGlobalShortcut({ commandId, appMode: 'document', targetKind: kind });
    expect(next === 'run').toBe(legacy === 'run');
  });
});

describe('decideGlobalShortcut: shipped configuration', () => {
  it('ships Tell Me and the global tools for every workspace; find/replace stays with the document', () => {
    expect(TELL_ME_ENABLED_MODES).toEqual(['document', 'spreadsheet', 'presentation']);
    expect(FIND_REPLACE_ENABLED_MODES).toEqual(['document']);
    expect(READING_MODES_ENABLED_MODES).toEqual(MODES);
  });

  it('opens Tell Me in the sheet and slide workspaces from every surface that is not owned by a pane or the editor', () => {
    const expected: Record<ShortcutTargetKind, ShortcutDecision> = {
      'sheet-grid': 'run',
      'slide-workspace': 'run',
      other: 'run',
      // the cell editor, formula bar, notes box and the like: Ctrl+K is not a text-editing key there
      'text-input': 'run',
      'side-pane': 'native',
      'editor-textarea': 'native',
    };
    for (const appMode of ['spreadsheet', 'presentation'] as const) {
      for (const targetKind of TARGETS) {
        expect(decideGlobalShortcut({ commandId: 'tools:tell-me', appMode, targetKind }), `${appMode}/${targetKind}`).toBe(expected[targetKind]);
      }
    }
  });

  it('workspace modes allow only Tell Me, the workspace switches and the global tools from non-typing surfaces', () => {
    const allowedTargets = ['sheet-grid', 'slide-workspace', 'other'] as const;
    const allowed = new Set(['view:spreadsheet', 'view:presentation', 'tools:tell-me']);
    for (const appMode of ['spreadsheet', 'presentation'] as const) {
      for (const commandId of COMMANDS) {
        for (const targetKind of allowedTargets) {
          const decision = decideGlobalShortcut({ commandId, appMode, targetKind });
          const isAllowed = allowed.has(commandId) || GLOBAL_TOOLS.includes(commandId);
          expect(decision === 'run', `${appMode}/${targetKind}/${commandId}`).toBe(isAllowed);
        }
      }
    }
  });

  it('no other registered shortcut reaches the document dispatcher in the sheet and slide workspaces', () => {
    const allowed = new Set(['view:spreadsheet', 'view:presentation', 'tools:tell-me']);
    const documentCommands = [...new Set(defaultShortcuts.map(([, id]) => id))].filter((id) => !allowed.has(id));
    expect(documentCommands.length).toBeGreaterThan(30);
    for (const appMode of ['spreadsheet', 'presentation'] as const) {
      for (const commandId of documentCommands) {
        for (const targetKind of TARGETS) {
          expect(decideGlobalShortcut({ commandId, appMode, targetKind }), `${appMode}/${targetKind}/${commandId}`).not.toBe('run');
        }
      }
    }
  });

  describe('real key events', () => {
    afterEach(() => {
      delete (globalThis as { navigator?: Navigator }).navigator;
      resetDesktopPlatformOverride();
    });

    const keyEvent = (over: Partial<Pick<KeyboardEvent, 'key' | 'code' | 'ctrlKey' | 'metaKey' | 'shiftKey' | 'altKey'>>) =>
      ({ key: '', code: '', ctrlKey: false, metaKey: false, shiftKey: false, altKey: false, ...over }) as KeyboardEvent;

    it('maps Ctrl+K and Alt+Q to Tell Me, and Ctrl+Z / B / I / S / X / C / V / A to document commands that stay unreachable', () => {
      Object.defineProperty(globalThis, 'navigator', { value: { platform: 'Win32', userAgent: 'Windows NT 10.0' }, configurable: true });
      const decide = (event: KeyboardEvent, appMode: AppMode, targetKind: ShortcutTargetKind) => {
        const commandId = matchGlobalShortcut(event, true);
        return commandId ? { commandId, decision: decideGlobalShortcut({ commandId, appMode, targetKind }) } : null;
      };
      for (const appMode of ['spreadsheet', 'presentation'] as const) {
        for (const targetKind of ['sheet-grid', 'slide-workspace', 'other', 'text-input'] as const) {
          expect(decide(keyEvent({ key: 'k', code: 'KeyK', ctrlKey: true }), appMode, targetKind)).toEqual({ commandId: 'tools:tell-me', decision: 'run' });
          expect(decide(keyEvent({ key: 'q', code: 'KeyQ', altKey: true }), appMode, targetKind)).toEqual({ commandId: 'tools:tell-me', decision: 'run' });
          // a Korean layout reports the jamo for the same physical key
          expect(decide(keyEvent({ key: 'ㅏ', code: 'KeyK', ctrlKey: true }), appMode, targetKind)).toEqual({ commandId: 'tools:tell-me', decision: 'run' });
        }
        for (const key of ['z', 'b', 'i', 's', 'x', 'c', 'v', 'a']) {
          for (const targetKind of TARGETS) {
            const result = decide(keyEvent({ key, code: `Key${key.toUpperCase()}`, ctrlKey: true }), appMode, targetKind);
            expect(result?.decision ?? 'ignore', `${appMode}/${targetKind}/Ctrl+${key}`).not.toBe('run');
          }
        }
      }
      // ... and in the document they keep working
      expect(decide(keyEvent({ key: 'z', code: 'KeyZ', ctrlKey: true }), 'document', 'other')).toEqual({ commandId: 'edit:undo', decision: 'run' });
      expect(decide(keyEvent({ key: 'k', code: 'KeyK', ctrlKey: true }), 'document', 'other')).toEqual({ commandId: 'tools:tell-me', decision: 'run' });
    });
  });

  it('keeps the open Tell Me palette modal in every mode: no shortcut (not even Ctrl+K) fires from under it', () => {
    for (const appMode of MODES) {
      for (const targetKind of TARGETS) {
        expect(decideGlobalShortcut({ commandId: 'tools:tell-me', appMode, targetKind, overlayOpen: true })).toBe('ignore');
        expect(decideGlobalShortcut({ commandId: 'edit:undo', appMode, targetKind, overlayOpen: true })).toBe('ignore');
      }
    }
  });

  it('deliberate fix: the cross-workspace switch is no longer dropped in the other workspace', () => {
    expect(legacyDecision('view:presentation', 'spreadsheet', 'other')).toBe('blocked');
    expect(decideGlobalShortcut({ commandId: 'view:presentation', appMode: 'spreadsheet', targetKind: 'other' })).toBe('run');
    expect(decideGlobalShortcut({ commandId: 'view:spreadsheet', appMode: 'presentation', targetKind: 'other' })).toBe('run');
  });

  it('never fires from the side pane or the typing controls of a workspace', () => {
    for (const appMode of MODES) {
      for (const commandId of COMMANDS) {
        expect(decideGlobalShortcut({ commandId, appMode, targetKind: 'side-pane' })).toBe('native');
      }
    }
    for (const appMode of ['spreadsheet', 'presentation'] as const) {
      for (const commandId of COMMANDS) {
        // Tell Me is the one typing-safe command (Ctrl+K is no text-editing key)
        if (commandId === 'tools:tell-me') continue;
        expect(decideGlobalShortcut({ commandId, appMode, targetKind: 'text-input' })).not.toBe('run');
      }
    }
  });

  it('any overlay (slideshow, sorter) suppresses everything', () => {
    for (const appMode of MODES) {
      for (const targetKind of TARGETS) {
        for (const commandId of COMMANDS) {
          expect(decideGlobalShortcut({ commandId, appMode, targetKind, overlayOpen: true })).toBe('ignore');
        }
      }
    }
  });
});

describe('decideGlobalShortcut: features can be enabled per mode via data', () => {
  const everywhere: ShortcutPolicyConfig = {
    tellMeModes: MODES,
    findReplaceModes: MODES,
    readingModes: MODES,
  };

  it('lets Tell Me through workspace surfaces and typing inputs once the mode is enabled', () => {
    for (const appMode of ['spreadsheet', 'presentation'] as const) {
      for (const targetKind of ['sheet-grid', 'slide-workspace', 'other', 'text-input'] as const) {
        expect(
          decideGlobalShortcut({ commandId: 'tools:tell-me', appMode, targetKind }, everywhere),
          `${appMode}/${targetKind}`,
        ).toBe('run');
      }
      expect(decideGlobalShortcut({ commandId: 'tools:tell-me', appMode, targetKind: 'side-pane' }, everywhere)).toBe('native');
      expect(decideGlobalShortcut({ commandId: 'tools:tell-me', appMode, targetKind: 'editor-textarea' }, everywhere)).toBe('native');
    }
  });

  it('typing inputs only pass the typing-safe commands', () => {
    for (const commandId of ['edit:find', 'edit:find-replace', 'view:dark-pages', 'view:focus-mode', 'view:spreadsheet']) {
      expect(
        decideGlobalShortcut({ commandId, appMode: 'spreadsheet', targetKind: 'text-input' }, everywhere),
        commandId,
      ).toBe('native');
    }
  });

  it('find/replace and dark/focus run from workspace surfaces only in enabled modes', () => {
    const sheetOnly: ShortcutPolicyConfig = { tellMeModes: ['document'], findReplaceModes: ['document', 'spreadsheet'], readingModes: ['presentation'] };
    expect(decideGlobalShortcut({ commandId: 'edit:find', appMode: 'spreadsheet', targetKind: 'sheet-grid' }, sheetOnly)).toBe('run');
    expect(decideGlobalShortcut({ commandId: 'edit:find-replace', appMode: 'presentation', targetKind: 'slide-workspace' }, sheetOnly)).toBe('ignore');
    expect(decideGlobalShortcut({ commandId: 'view:focus-mode', appMode: 'presentation', targetKind: 'slide-workspace' }, sheetOnly)).toBe('run');
    expect(decideGlobalShortcut({ commandId: 'view:dark-pages', appMode: 'spreadsheet', targetKind: 'other' }, sheetOnly)).toBe('ignore');
    // document mode honours the data too: the reading toggles are disabled there in this config
    expect(decideGlobalShortcut({ commandId: 'view:dark-pages', appMode: 'document', targetKind: 'other' }, sheetOnly)).toBe('ignore');
    expect(decideGlobalShortcut({ commandId: 'edit:undo', appMode: 'document', targetKind: 'other' }, sheetOnly)).toBe('run');
  });

  it('never routes the document find commands from the slide workspace, even when its mode is listed', () => {
    for (const commandId of ['edit:find', 'edit:find-replace', 'edit:find-again']) {
      for (const targetKind of TARGETS) {
        expect(decideGlobalShortcut({ commandId, appMode: 'presentation', targetKind }, everywhere), `${commandId}/${targetKind}`).not.toBe('run');
      }
      expect(decideGlobalShortcut({ commandId, appMode: 'presentation', targetKind: 'slide-workspace' }, everywhere)).toBe('ignore');
    }
    // the other workspaces and the document keep following the data
    expect(decideGlobalShortcut({ commandId: 'edit:find', appMode: 'spreadsheet', targetKind: 'sheet-grid' }, everywhere)).toBe('run');
    expect(decideGlobalShortcut({ commandId: 'edit:find', appMode: 'document', targetKind: 'other' }, everywhere)).toBe('run');
    expect(buildCommandModeTable(everywhere).get('edit:find')).toEqual(['document', 'spreadsheet']);
  });

  it('keeps the document editor textarea allowlist when Tell Me is enabled', () => {
    expect(decideGlobalShortcut({ commandId: 'tools:tell-me', appMode: 'document', targetKind: 'editor-textarea' })).toBe('run');
    expect(decideGlobalShortcut({ commandId: 'edit:find', appMode: 'document', targetKind: 'editor-textarea' })).toBe('native');
  });

  it('the default table is derived from the exported constants', () => {
    const table = buildCommandModeTable(DEFAULT_SHORTCUT_POLICY);
    expect(table.get('tools:tell-me')).toEqual(MODES);
    expect(table.get('view:spreadsheet')).toEqual(MODES);
    for (const id of GLOBAL_TOOLS) expect(table.get(id), id).toEqual(MODES);
    expect(table.has('edit:undo')).toBe(false);
  });

  it('the global tools reach the sheet and slide surfaces but never leak document-only shortcuts', () => {
    for (const appMode of ['spreadsheet', 'presentation'] as const) {
      const target = appMode === 'spreadsheet' ? 'sheet-grid' : 'slide-workspace';
      for (const id of GLOBAL_TOOLS) {
        expect(decideGlobalShortcut({ commandId: id, appMode, targetKind: target }), `${appMode}/${id}`).toBe('run');
        expect(decideGlobalShortcut({ commandId: id, appMode, targetKind: 'text-input' }), `${appMode}/${id}/input`).toBe('native');
        expect(decideGlobalShortcut({ commandId: id, appMode, targetKind: 'side-pane' }), `${appMode}/${id}/pane`).toBe('native');
        expect(decideGlobalShortcut({ commandId: id, appMode, targetKind: 'other', overlayOpen: true })).toBe('ignore');
      }
      for (const id of ['file:save', 'edit:undo', 'format:grow-font', 'edit:find']) {
        expect(decideGlobalShortcut({ commandId: id, appMode, targetKind: target }), `${appMode}/${id}`).toBe('ignore');
      }
    }
  });
});

function el(over: {
  tagName?: string;
  classes?: string[];
  editable?: boolean;
  inside?: string[];
}) {
  return {
    tagName: over.tagName ?? 'DIV',
    isContentEditable: over.editable ?? false,
    classList: { contains: (c: string) => (over.classes ?? []).includes(c) },
    closest: (selector: string) => ((over.inside ?? []).includes(selector) ? {} : null),
  };
}

describe('classifyShortcutTarget', () => {
  it.each([
    [el({ tagName: 'DIV', inside: ['#hop-table-sheet-pane'] }), 'side-pane'],
    [el({ tagName: 'INPUT', inside: ['#hop-table-sheet-pane'] }), 'side-pane'],
    // shared side sheet instances (slides / canvas / chart) carry the class instead of the document pane id
    [el({ tagName: 'DIV', inside: ['.hop-ts-pane'] }), 'side-pane'],
    [el({ tagName: 'INPUT', inside: ['.hop-ts-pane'] }), 'side-pane'],
    [el({ tagName: 'DIV', inside: ['.hop-dc-pane'] }), 'side-pane'],
    [el({ tagName: 'TEXTAREA', inside: ['.hop-dc-pane'] }), 'side-pane'],
    [el({ tagName: 'SELECT', inside: ['.hop-dc-pane'] }), 'side-pane'],
    [el({ tagName: 'DIV', inside: ['#hop-slide-presenter'] }), 'side-pane'],
    [el({ tagName: 'TEXTAREA', classes: ['ime-input'] }), 'editor-textarea'],
    [el({ tagName: 'TEXTAREA', inside: ['#scroll-container'] }), 'editor-textarea'],
    [el({ tagName: 'TEXTAREA' }), 'text-input'],
    [el({ tagName: 'INPUT' }), 'text-input'],
    [el({ tagName: 'SELECT' }), 'text-input'],
    [el({ tagName: 'DIV', editable: true }), 'text-input'],
    [el({ tagName: 'TEXTAREA', inside: ['#hop-slide-workspace'] }), 'text-input'],
    [el({ tagName: 'DIV', inside: ['#hop-slide-workspace'] }), 'slide-workspace'],
    [el({ tagName: 'DIV', inside: ['#hop-sheet-workspace'] }), 'sheet-grid'],
    [el({ tagName: 'BUTTON' }), 'other'],
    [{}, 'other'],
    [null, 'other'],
    ['not an element', 'other'],
  ] as const)('%#', (target, expected) => {
    expect(classifyShortcutTarget(target)).toBe(expected);
  });

  it('lower-case tag names (XHTML) are recognised', () => {
    expect(classifyShortcutTarget(el({ tagName: 'input' }))).toBe('text-input');
  });
});

describe('isShortcutOverlayOpen', () => {
  it('is true when any blocking overlay exists', () => {
    expect(isShortcutOverlayOpen(() => null)).toBe(false);
    expect(isShortcutOverlayOpen((id) => (id === 'hop-slideshow-overlay' ? {} : null))).toBe(true);
    expect(isShortcutOverlayOpen((id) => (id === 'hop-slide-sorter' ? {} : null))).toBe(true);
    expect(isShortcutOverlayOpen((id) => (id === 'hop-tell-me-backdrop' ? {} : null))).toBe(true);
  });
});

describe('decision type', () => {
  it('only returns run, native or ignore', () => {
    const seen = new Set<ShortcutDecision>();
    for (const appMode of MODES) {
      for (const targetKind of TARGETS) {
        for (const commandId of COMMANDS) {
          seen.add(decideGlobalShortcut({ commandId, appMode, targetKind }));
        }
      }
    }
    expect([...seen].sort()).toEqual(['ignore', 'native', 'run']);
  });
});

describe('decideWorkspaceFileShortcut (slide-06)', () => {
  const base = { targetKind: 'other' as const };
  it('maps save / save-as / open / new to the workspace file actions in sheet and slides', () => {
    expect(decideWorkspaceFileShortcut({ ...base, commandId: 'file:save', appMode: 'presentation' })).toEqual({ kind: 'command', id: 'slide:export-pptx' });
    expect(decideWorkspaceFileShortcut({ ...base, commandId: 'file:save-as', appMode: 'presentation' })).toEqual({ kind: 'command', id: 'slide:export-pptx' });
    expect(decideWorkspaceFileShortcut({ ...base, commandId: 'file:save', appMode: 'spreadsheet' })).toEqual({ kind: 'command', id: 'sheet:save-xlsx' });
    expect(decideWorkspaceFileShortcut({ ...base, commandId: 'file:open', appMode: 'spreadsheet' })).toEqual({ kind: 'open' });
    expect(decideWorkspaceFileShortcut({ ...base, commandId: 'file:new-doc', appMode: 'presentation' })).toEqual({ kind: 'new' });
  });
  it('never applies in document mode, behind overlays, in side panes or to other commands', () => {
    expect(decideWorkspaceFileShortcut({ ...base, commandId: 'file:save', appMode: 'document' })).toBeNull();
    expect(decideWorkspaceFileShortcut({ ...base, commandId: 'file:save', appMode: 'presentation', overlayOpen: true })).toBeNull();
    expect(decideWorkspaceFileShortcut({ commandId: 'file:save', appMode: 'spreadsheet', targetKind: 'side-pane' })).toBeNull();
    expect(decideWorkspaceFileShortcut({ ...base, commandId: 'edit:paste', appMode: 'spreadsheet' })).toBeNull();
  });
});

describe('matchWorkspaceOnlyShortcut (slide-06 Ctrl+N)', () => {
  const key = (over: Partial<KeyboardEvent>) => ({ key: 'n', code: 'KeyN', ctrlKey: true, metaKey: false, shiftKey: false, altKey: false, ...over });
  it('maps Ctrl/Cmd+N to a new workbook/deck only inside the workspaces', () => {
    expect(matchWorkspaceOnlyShortcut(key({}), 'presentation')).toBe('file:new-doc');
    expect(matchWorkspaceOnlyShortcut(key({ ctrlKey: false, metaKey: true }), 'spreadsheet')).toBe('file:new-doc');
    expect(matchWorkspaceOnlyShortcut(key({ key: 'ㅜ' }), 'spreadsheet')).toBe('file:new-doc');
    expect(matchWorkspaceOnlyShortcut(key({}), 'document')).toBeNull();
    expect(matchWorkspaceOnlyShortcut(key({ shiftKey: true }), 'presentation')).toBeNull();
    expect(matchWorkspaceOnlyShortcut(key({ ctrlKey: false }), 'presentation')).toBeNull();
  });
});
