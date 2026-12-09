import { describe, expect, it } from 'vitest';
import { setLocale } from '@/upstream/i18n';
import { t } from '../hop-i18n';
import { ACTION_CATEGORY_KEYS, ACTION_NEED_REASON_KEYS } from '../host/wordcraft/tell-me-modes';
import { SHEET_COMMAND_IDS, isSheetCommandId } from './sheet-command-ids';
import { SHEET_ACTION_ROWS, buildSheetActionDefs } from './sheet-tell-me-actions';

const HANGUL = /[가-힣]/;
const LATIN = /[a-z]{3}/i;

describe('sheet Tell Me actions: completeness', () => {
  it('has a row for every SHEET_COMMAND_IDS id (add one row per new id)', () => {
    const missing = SHEET_COMMAND_IDS.filter((id) => !SHEET_ACTION_ROWS[id]);
    expect(missing, `add a row in spreadsheet/sheet-tell-me-actions.ts for: ${missing.join(', ')}`).toEqual([]);
  });

  it('has no row for an id that no longer exists', () => {
    const stale = Object.keys(SHEET_ACTION_ROWS).filter((id) => !isSheetCommandId(id));
    expect(stale).toEqual([]);
  });

  it('builds one action per id, in the order of SHEET_COMMAND_IDS, without duplicates', () => {
    const defs = buildSheetActionDefs();
    expect(defs.map((def) => def.id)).toEqual([...SHEET_COMMAND_IDS]);
    expect(new Set(defs.map((def) => def.id)).size).toBe(defs.length);
    expect(defs.every((def) => def.id.startsWith('sheet:'))).toBe(true);
  });

  it.each(['ko', 'en'] as const)('every label is translated in %s and every row has ko + en keywords', (locale) => {
    setLocale(locale);
    const problems: string[] = [];
    for (const def of buildSheetActionDefs()) {
      const label = t(def.labelKey);
      if (!label || label === def.labelKey) problems.push(`${def.id}: label key ${def.labelKey} has no ${locale} text`);
      if (!HANGUL.test(def.keywords)) problems.push(`${def.id}: keywords lack Korean words`);
      if (!LATIN.test(def.keywords)) problems.push(`${def.id}: keywords lack English words`);
      if (!(def.category in ACTION_CATEGORY_KEYS)) problems.push(`${def.id}: unknown category ${def.category}`);
      if (def.needs && !(def.needs in ACTION_NEED_REASON_KEYS)) problems.push(`${def.id}: unknown need ${def.needs}`);
      if (/WordCraft|DeckCraft|GridCraft|ShowCraft/i.test(`${label} ${def.keywords}`)) problems.push(`${def.id}: external product name`);
    }
    expect(problems).toEqual([]);
  });

  it('labels are unique inside the palette, so two rows never read the same', () => {
    setLocale('en');
    const labels = buildSheetActionDefs().map((def) => t(def.labelKey));
    const duplicates = labels.filter((label, index) => labels.indexOf(label) !== index);
    expect(duplicates).toEqual([]);
  });

  it('declares the selection / data preconditions the host would otherwise reject silently', () => {
    const needs = Object.fromEntries(buildSheetActionDefs().map((def) => [def.id, def.needs]));
    expect(needs['sheet:sort-asc']).toBe('data');
    expect(needs['sheet:sort-desc']).toBe('data');
    expect(needs['sheet:filter']).toBe('data');
    expect(needs['sheet:send-table-to-slide']).toBe('data');
    expect(needs['sheet:send-chart-to-slide']).toBe('chart');
    expect(needs['sheet:chart-column']).toBe('chart-data');
    expect(needs['sheet:find']).toBeUndefined();
    expect(needs['sheet:print']).toBeUndefined();
  });

  it('shows a real shortcut only where the sheet really binds one', () => {
    const shortcuts = Object.fromEntries(buildSheetActionDefs().filter((def) => def.shortcut).map((def) => [def.id, def.shortcut]));
    expect(shortcuts).toMatchObject({ 'sheet:find': 'Ctrl+F', 'sheet:replace': 'Ctrl+H', 'sheet:undo': 'Ctrl+Z', 'sheet:print': 'Ctrl+P' });
  });
});
