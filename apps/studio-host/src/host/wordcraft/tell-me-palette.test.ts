import { describe, expect, it } from 'vitest';
import { setLocale } from '@/upstream/i18n';
import {
  MAX_QUERY_LENGTH,
  MAX_RESULTS,
  MAX_UNAVAILABLE,
  buildPaletteSections,
  firstSelectable,
  flattenSections,
  moveSelection,
  normalizeQuery,
} from './tell-me-palette';
import { TELL_ME_SUGGESTED_IDS_BY_MODE, type PaletteEntry } from './tell-me-modes';
import { ALL_MET, NONE_MET, paletteEntriesFor } from './tell-me-test-fixtures';

function row(id: string, enabled = true, label = id): PaletteEntry {
  return { id, label, category: 'edit', keywords: label, enabled, reason: enabled ? undefined : 'because', meta: '', source: 'provider' };
}

describe('normalizeQuery', () => {
  it('trims, composes Hangul to NFC and strips control and zero-width characters', () => {
    expect(normalizeQuery('  정렬  ')).toBe('정렬');
    expect(normalizeQuery('신'.normalize('NFD'))).toBe('신');
    expect(normalizeQuery('so​rt\u0000\u0007')).toBe('sort');
    expect(normalizeQuery('\n\t')).toBe('');
  });

  it('folds full-width Latin and drops bidi overrides and soft hyphens (written as escapes: invisible in an editor)', () => {
    expect(normalizeQuery('\uff33\uff2f\uff32\uff34')).toBe('SORT');
    expect(normalizeQuery('\u202esort\u202c')).toBe('sort');
    expect(normalizeQuery('so\u00adrt')).toBe('sort');
    expect(normalizeQuery('so\u200brt\ufeff')).toBe('sort');
    expect(normalizeQuery('\u2066chart\u2069')).toBe('chart');
  });

  it('bounds a pasted megabyte and never throws on hostile input', () => {
    const huge = 'a'.repeat(1_000_000);
    expect(normalizeQuery(huge)).toHaveLength(MAX_QUERY_LENGTH);
    expect(() => normalizeQuery('<img src=x onerror=alert(1)>'.repeat(50))).not.toThrow();
    expect(normalizeQuery('[a-z]+(?:.*)\\')).toBe('[a-z]+(?:.*)\\');
  });
});

describe('buildPaletteSections', () => {
  it('idle: a recent id that is gone or cannot run is dropped, and suggestions that do not exist are skipped', () => {
    const entries = [row('a'), row('b'), row('c', false), row('d')];
    expect(TELL_ME_SUGGESTED_IDS_BY_MODE.spreadsheet.length).toBeGreaterThan(0);
    const sections = buildPaletteSections({ mode: 'spreadsheet', query: '', entries, recentIds: ['b', 'c', 'gone'] });
    expect(sections.map((section) => section.kind)).toEqual(['recent']);
    expect(sections[0].entries.map((entry) => entry.id)).toEqual(['b']);
  });

  it('idle in a real palette: recents win over suggestions and disabled ones never show', () => {
    setLocale('en');
    const entries = paletteEntriesFor('presentation', (need) => need !== 'object');
    const sections = buildPaletteSections({ mode: 'presentation', query: '', entries, recentIds: ['slide:new', 'slide:delete-object'] });
    expect(sections.map((section) => section.kind)).toEqual(['recent', 'suggested']);
    expect(sections[0].entries.map((entry) => entry.id)).toEqual(['slide:new']);
    const suggested = sections[1].entries.map((entry) => entry.id);
    expect(suggested).not.toContain('slide:new');
    expect(suggested).toContain('slide:start-show');
    expect(flattenSections(sections).every((entry) => entry.enabled)).toBe(true);
  });

  it('search in a workspace: runnable rows first, unavailable rows after them in their own section', () => {
    setLocale('en');
    const entries = [row('sheet:sort-asc', false, 'Sort A to Z'), row('sheet:sort-desc', true, 'Sort Z to A'), row('sheet:find', true, 'Find')];
    const sections = buildPaletteSections({ mode: 'spreadsheet', query: 'sort', entries, recentIds: [] });
    expect(sections.map((section) => section.kind)).toEqual(['results', 'unavailable']);
    expect(sections[0].entries.map((entry) => entry.id)).toEqual(['sheet:sort-desc']);
    expect(sections[1].entries.map((entry) => entry.id)).toEqual(['sheet:sort-asc']);
    expect(sections[1].entries[0].reason).toBe('because');
  });

  it('equal ranks keep the curated order in a workspace but stay label-sorted in the document', () => {
    const entries = [row('x:z', true, 'Item Z'), row('x:a', true, 'Item A')];
    const workspace = buildPaletteSections({ mode: 'spreadsheet', query: 'item', entries, recentIds: [] });
    expect(workspace[0].entries.map((entry) => entry.id)).toEqual(['x:z', 'x:a']);
    const document = buildPaletteSections({ mode: 'document', query: 'item', entries, recentIds: [] });
    expect(document[0].entries.map((entry) => entry.id)).toEqual(['x:a', 'x:z']);
  });

  it('the document list has never shown disabled commands and still does not', () => {
    const entries = [row('edit:undo', false, 'Undo'), row('edit:redo', true, 'Redo')];
    const sections = buildPaletteSections({ mode: 'document', query: 'do', entries, recentIds: [] });
    expect(sections.map((section) => section.kind)).toEqual(['results']);
    expect(sections[0].entries.map((entry) => entry.id)).toEqual(['edit:redo']);
  });

  it('bounds the number of rows, and drops empty sections', () => {
    const many = Array.from({ length: 80 }, (_, i) => row(`x:${i}`, i % 2 === 0, `item ${i}`));
    const sections = buildPaletteSections({ mode: 'spreadsheet', query: 'item', entries: many, recentIds: [] });
    expect(sections[0].entries).toHaveLength(MAX_RESULTS);
    expect(sections[1].entries).toHaveLength(MAX_UNAVAILABLE);
    expect(buildPaletteSections({ mode: 'spreadsheet', query: 'zzzz', entries: many, recentIds: [] })).toEqual([]);
  });

  it('a query that is only invisible characters behaves like an empty query', () => {
    const entries = [row('a')];
    const idle = buildPaletteSections({ mode: 'spreadsheet', query: '', entries, recentIds: ['a'] });
    expect(buildPaletteSections({ mode: 'spreadsheet', query: '​ \u0000', entries, recentIds: ['a'] })).toEqual(idle);
  });

  it('shows disabled suggestions nowhere when nothing can run', () => {
    setLocale('en');
    const entries = paletteEntriesFor('spreadsheet', NONE_MET);
    const sections = buildPaletteSections({ mode: 'spreadsheet', query: '', entries, recentIds: [] });
    expect(flattenSections(sections).every((entry) => entry.enabled)).toBe(true);
    expect(flattenSections(buildPaletteSections({ mode: 'spreadsheet', query: 'chart', entries, recentIds: [] })).length).toBeGreaterThan(0);
    const all = paletteEntriesFor('spreadsheet', ALL_MET);
    expect(all.some((entry) => !entry.enabled)).toBe(false);
  });
});

describe('selection movement', () => {
  const rows = [row('a'), row('b', false), row('c'), row('d', false)];

  it('starts at the first runnable row and skips disabled rows', () => {
    expect(firstSelectable(rows)).toBe(0);
    expect(firstSelectable([row('x', false)])).toBe(-1);
    expect(moveSelection(rows, 0, 1)).toBe(2);
    expect(moveSelection(rows, 2, -1)).toBe(0);
  });

  it('wraps around in both directions', () => {
    expect(moveSelection(rows, 2, 1)).toBe(0);
    expect(moveSelection(rows, 0, -1)).toBe(2);
  });

  it('from nothing selected, Down picks the first runnable row and Up the last', () => {
    expect(moveSelection(rows, -1, 1)).toBe(0);
    expect(moveSelection(rows, -1, -1)).toBe(2);
    expect(moveSelection(rows, 99, 1)).toBe(0);
  });

  it('returns -1 when no row can run, and for an empty list', () => {
    expect(moveSelection([row('a', false), row('b', false)], 0, 1)).toBe(-1);
    expect(moveSelection([], -1, 1)).toBe(-1);
  });
});
