import { describe, expect, it } from 'vitest';
import { SHEET_COMMAND_IDS } from '../spreadsheet/sheet-command-ids';
import { SLIDE_COMMAND_IDS } from '../presentation/slide-command-ids';
import { commandContributions } from './command-runtime';
import { EVENT_BUS_ONLY_SHEET_COMMANDS, EVENT_BUS_ONLY_SLIDE_COMMANDS } from './workspace-command-allowlist';

/**
 * cq-22 / cq-23: every sheet:/slide: id of the workspace vocabularies is either a registry CommandDef (command
 * palette, shortcuts, registry mirror) or listed as event-bus only, with a reason, in workspace-command-allowlist.ts.
 */
const registered = new Set(commandContributions.flat().map((command) => command.id));

describe('workspace command registry completeness', () => {
  it.each([
    ['sheet', SHEET_COMMAND_IDS, EVENT_BUS_ONLY_SHEET_COMMANDS],
    ['slide', SLIDE_COMMAND_IDS, EVENT_BUS_ONLY_SLIDE_COMMANDS],
  ] as const)('%s ids are registered or explicitly allowlisted', (_name, ids, allowlist) => {
    const missing = ids.filter((id) => !registered.has(id) && !(id in allowlist));
    expect(missing).toEqual([]);
  });

  it.each([
    ['sheet', SHEET_COMMAND_IDS, EVENT_BUS_ONLY_SHEET_COMMANDS],
    ['slide', SLIDE_COMMAND_IDS, EVENT_BUS_ONLY_SLIDE_COMMANDS],
  ] as const)('%s allowlist has no stale or registered entries and every entry has a reason', (_name, ids, allowlist) => {
    for (const [id, reason] of Object.entries(allowlist)) {
      expect((ids as readonly string[]).includes(id), id).toBe(true);
      expect(registered.has(id), id).toBe(false);
      expect(reason.length, id).toBeGreaterThan(10);
    }
  });

  it('registers sheet:send-table-to-doc next to its sibling send commands', () => {
    for (const id of ['sheet:send-table-to-slide', 'sheet:send-chart-to-slide', 'sheet:send-chart-to-doc', 'sheet:send-table-to-doc']) {
      expect(registered.has(id), id).toBe(true);
    }
  });
});
