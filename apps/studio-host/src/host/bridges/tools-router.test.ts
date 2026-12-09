import { describe, expect, it, vi } from 'vitest';
import { SHEET_COMMAND_IDS } from '../../spreadsheet/sheet-command-ids';
import { SLIDE_COMMAND_IDS } from '../../presentation/slide-command-ids';
import type { AppMode } from './app-mode';
import {
  TOOLS_ROUTE_EVENT,
  TOOL_COMMAND_IDS,
  activeViewState,
  emitToolCommand,
  isToolCommandId,
  routeToolCommand,
  toolCanExecute,
  workspaceCommandFor,
  type ToolCommandId,
  type ToolRoute,
} from './tools-router';

const MODES: AppMode[] = ['document', 'spreadsheet', 'presentation'];

describe('routeToolCommand decision table', () => {
  const table: Array<[ToolCommandId, AppMode, string, string | undefined]> = [
    ['tools:word-count', 'document', 'document', undefined],
    ['tools:word-count', 'spreadsheet', 'sheet:stats', undefined],
    ['tools:word-count', 'presentation', 'slide:stats', undefined],
    ['tools:read-aloud', 'document', 'document', undefined],
    ['tools:read-aloud', 'spreadsheet', 'sheet:read-aloud', 'sheet:stop-read-aloud'],
    ['tools:read-aloud', 'presentation', 'slide:read-aloud', 'slide:stop-read-aloud'],
    ['view:dark-pages', 'document', 'document', undefined],
    ['view:dark-pages', 'spreadsheet', 'sheet:dark-mode', undefined],
    ['view:dark-pages', 'presentation', 'slide:dark-mode', undefined],
    ['view:focus-mode', 'document', 'document', undefined],
    ['view:focus-mode', 'spreadsheet', 'sheet:focus-mode', undefined],
    ['view:focus-mode', 'presentation', 'slide:focus-mode', undefined],
  ];

  it.each(table)('%s in %s -> %s', (commandId, mode, run, stop) => {
    const route = routeToolCommand(commandId, mode);
    expect(route).not.toBeNull();
    if (run === 'document') {
      expect(route?.target).toBe('document');
      return;
    }
    expect(route?.target).toBe(mode);
    expect((route as { run: string }).run).toBe(run);
    expect((route as { stop?: string }).stop).toBe(stop);
  });

  it('covers every command in every mode (12 cells)', () => {
    let cells = 0;
    for (const id of TOOL_COMMAND_IDS) {
      for (const mode of MODES) {
        expect(routeToolCommand(id, mode)).not.toBeNull();
        cells += 1;
      }
    }
    expect(cells).toBe(12);
  });

  it('never routes a command it does not own', () => {
    for (const id of ['tools:tell-me', 'edit:find', 'view:spreadsheet', 'sheet:stats', '', 'tools:word-count ', 'TOOLS:WORD-COUNT']) {
      for (const mode of MODES) expect(routeToolCommand(id, mode)).toBeNull();
    }
    expect(isToolCommandId(undefined)).toBe(false);
    expect(isToolCommandId(42)).toBe(false);
    expect(isToolCommandId('__proto__')).toBe(false);
  });

  it('only names workspace commands that the hosts understand', () => {
    const sheetIds = new Set<string>(SHEET_COMMAND_IDS);
    const slideIds = new Set<string>(SLIDE_COMMAND_IDS);
    for (const id of TOOL_COMMAND_IDS) {
      const sheet = routeToolCommand(id, 'spreadsheet') as { run: string; stop?: string };
      const slide = routeToolCommand(id, 'presentation') as { run: string; stop?: string };
      expect(sheetIds.has(sheet.run)).toBe(true);
      expect(slideIds.has(slide.run)).toBe(true);
      if (sheet.stop) expect(sheetIds.has(sheet.stop)).toBe(true);
      if (slide.stop) expect(slideIds.has(slide.stop)).toBe(true);
    }
  });
});

describe('workspaceCommandFor (read aloud is a toggle)', () => {
  const sheet = routeToolCommand('tools:read-aloud', 'spreadsheet') as Extract<ToolRoute, { run: string }>;
  const stats = routeToolCommand('tools:word-count', 'presentation') as Extract<ToolRoute, { run: string }>;
  it('starts when idle and stops while the bar is up', () => {
    expect(workspaceCommandFor(sheet, false)).toBe('sheet:read-aloud');
    expect(workspaceCommandFor(sheet, true)).toBe('sheet:stop-read-aloud');
  });
  it('ignores the reading state for actions that have no stop', () => {
    expect(workspaceCommandFor(stats, true)).toBe('slide:stats');
    expect(workspaceCommandFor(stats, false)).toBe('slide:stats');
  });
});

describe('toolCanExecute', () => {
  it('document: needs an open document, exactly as before', () => {
    expect(toolCanExecute(true, 'document')).toBe(true);
    expect(toolCanExecute(false, 'document')).toBe(false);
  });
  it('workspaces: always ready, whatever the (hidden) document says', () => {
    for (const mode of ['spreadsheet', 'presentation'] as const) {
      expect(toolCanExecute(false, mode)).toBe(true);
      expect(toolCanExecute(true, mode)).toBe(true);
    }
  });
  it('reads the live app mode by default (no #studio-root in node = document)', () => {
    expect(toolCanExecute(false)).toBe(false);
    expect(toolCanExecute(true)).toBe(true);
  });
});

describe('emitToolCommand', () => {
  it('document: only the legacy event fires (Hangul / Word unchanged)', () => {
    const emit = vi.fn();
    const route = emitToolCommand({ emit }, 'view:dark-pages', 'hop-dark-pages-toggle', 'document');
    expect(route.target).toBe('document');
    expect(emit).toHaveBeenCalledTimes(1);
    expect(emit).toHaveBeenCalledWith('hop-dark-pages-toggle');
  });
  it.each(['spreadsheet', 'presentation'] as const)('%s: one route event, the document event never fires', (mode) => {
    const emit = vi.fn();
    emitToolCommand({ emit }, 'tools:word-count', 'hop-word-count-open', mode);
    expect(emit).toHaveBeenCalledTimes(1);
    expect(emit.mock.calls[0][0]).toBe(TOOLS_ROUTE_EVENT);
    expect(emit.mock.calls[0][1]).toMatchObject({ target: mode, commandId: 'tools:word-count', action: 'stats' });
  });
});

describe('activeViewState', () => {
  const states = {
    document: { dark: true, focus: false },
    spreadsheet: { dark: false, focus: true },
  };
  it('shows the state of the workspace on screen only', () => {
    expect(activeViewState('document', states)).toEqual({ dark: true, focus: false });
    expect(activeViewState('spreadsheet', states)).toEqual({ dark: false, focus: true });
  });
  it('a workspace that reported nothing is off', () => {
    expect(activeViewState('presentation', states)).toEqual({ dark: false, focus: false });
  });
});
