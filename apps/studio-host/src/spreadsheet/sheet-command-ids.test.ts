import { describe, expect, it } from 'vitest';
import { SHEET_COMMAND_IDS, isSheetCommandId } from './sheet-command-ids';

describe('sheet command ids', () => {
  it('are unique and namespaced', () => {
    expect(new Set(SHEET_COMMAND_IDS).size).toBe(SHEET_COMMAND_IDS.length);
    for (const id of SHEET_COMMAND_IDS) expect(id).toMatch(/^sheet:[a-z-]+$/);
  });

  it('recognizes only registered ids', () => {
    expect(isSheetCommandId('sheet:find')).toBe(true);
    expect(isSheetCommandId('sheet:unknown')).toBe(false);
    expect(isSheetCommandId('edit:find')).toBe(false);
    expect(isSheetCommandId('')).toBe(false);
  });

  it('cover print / PDF and the view modes', () => {
    for (const id of ['sheet:print', 'sheet:print-selection', 'sheet:dark-mode', 'sheet:focus-mode']) {
      expect(isSheetCommandId(id)).toBe(true);
    }
  });

  it('cover statistics and read aloud', () => {
    for (const id of ['sheet:stats', 'sheet:read-aloud', 'sheet:stop-read-aloud']) {
      expect(isSheetCommandId(id)).toBe(true);
    }
  });

  it('cover find, replace and the three send actions', () => {
    for (const id of ['sheet:find', 'sheet:replace', 'sheet:send-table-to-slide', 'sheet:send-chart-to-slide', 'sheet:send-chart-to-doc']) {
      expect(isSheetCommandId(id)).toBe(true);
    }
  });
});
