import { describe, expect, it } from 'vitest';
import { setLocale } from '@/upstream/i18n';
import { t } from '../../hop-i18n';
import {
  ACTION_CATEGORY_KEYS,
  ACTION_NEED_REASON_KEYS,
  MODE_AGNOSTIC_COMMAND_IDS,
  MODE_AWARE_COMMAND_IDS,
  TELL_ME_SUGGESTED_IDS_BY_MODE,
  adaptRegistryEntry,
  entriesForMode,
  isOfferedInMode,
  paletteTextKeys,
  providerEntry,
  type ModeActionDef,
  type PaletteEntry,
  type WorkspaceMode,
} from './tell-me-modes';
import { buildPaletteSections, flattenSections } from './tell-me-palette';
import { TELL_ME_SUGGESTED_IDS } from './tell-me-model';
import { NONE_MET, paletteEntriesFor, productionRegistry, providerEntriesFor, registryEntriesFor } from './tell-me-test-fixtures';

const WORKSPACES: readonly WorkspaceMode[] = ['spreadsheet', 'presentation'];
const identity = (key: string) => key;

describe('Tell Me modes: document stays as it was', () => {
  it('lists every registry command, with the raw id as the meta text when there is no shortcut', () => {
    setLocale('ko');
    const registry = productionRegistry();
    const expected = registry.getAllIds().filter((id) => id !== 'tools:tell-me');
    expect(registryEntriesFor('document').map((entry) => entry.id)).toEqual(expected);
    const plain = adaptRegistryEntry('document', { id: 'table:create', label: '표 만들기', enabled: true }, identity);
    expect(plain?.meta).toBe('table:create');
    const withShortcut = adaptRegistryEntry('document', { id: 'edit:undo', label: '실행 취소', shortcut: 'Ctrl+Z', enabled: true }, identity);
    expect(withShortcut?.meta).toBe('Ctrl+Z');
    expect(withShortcut?.source).toBe('registry');
  });

  it('adds nothing from providers in the document and keeps the document suggestions', () => {
    const provider: PaletteEntry = { ...adaptRegistryEntry('document', { id: 'sheet:find', label: 'x', enabled: true }, identity)!, source: 'provider' };
    const rows = entriesForMode('document', [], [provider]);
    expect(rows).toEqual([]);
    expect(TELL_ME_SUGGESTED_IDS_BY_MODE.document).toBe(TELL_ME_SUGGESTED_IDS);
    expect(paletteTextKeys('document')).toEqual({
      placeholder: 'hop.tellMe.placeholder',
      title: 'hop.tellMe.title',
      suggested: 'hop.tellMe.suggested',
      noResults: 'hop.tellMe.noResults',
    });
  });
});

describe('Tell Me modes: a workspace never offers a document-only command', () => {
  const documentOnlyPrefixes = ['format:', 'table:', 'edit:', 'insert:', 'page:', 'design:'];

  it.each(WORKSPACES)('%s: only agnostic registry ids pass the filter', (mode) => {
    const registryIds = productionRegistry().getAllIds();
    const offered = registryIds.filter((id) => isOfferedInMode(mode, id));
    for (const id of offered) {
      expect(MODE_AGNOSTIC_COMMAND_IDS.has(id) || MODE_AWARE_COMMAND_IDS[mode].has(id), id).toBe(true);
    }
    for (const id of registryIds) {
      if (documentOnlyPrefixes.some((prefix) => id.startsWith(prefix))) expect(isOfferedInMode(mode, id), id).toBe(false);
    }
    // the document-only commands people would expect to leak: undo/bold/print/slideshow/word count/read aloud ...
    for (const id of ['edit:undo', 'edit:redo', 'format:bold', 'format:italic', 'file:print', 'file:save', 'view:slideshow', 'view:slide-sorter',
      'tools:word-count', 'tools:read-aloud', 'view:dark-pages', 'view:focus-mode', 'tools:doc-to-deck', 'view:selection-pane', 'edit:find-replace']) {
      expect(isOfferedInMode(mode, id), id).toBe(false);
    }
  });

  it.each(WORKSPACES)('%s: the assembled palette is exactly provider actions plus the agnostic registry commands', (mode) => {
    setLocale('en');
    const rows = paletteEntriesFor(mode);
    const providerIds = new Set(providerEntriesFor(mode).map((entry) => entry.id));
    expect(providerIds.size).toBeGreaterThan(30);
    for (const row of rows) {
      if (row.source === 'provider') expect(providerIds.has(row.id), row.id).toBe(true);
      else expect(MODE_AGNOSTIC_COMMAND_IDS.has(row.id), row.id).toBe(true);
    }
    expect(new Set(rows.map((row) => row.id)).size).toBe(rows.length);
    const otherPrefix = mode === 'spreadsheet' ? 'slide:' : 'sheet:';
    expect(rows.filter((row) => row.id.startsWith(otherPrefix))).toEqual([]);
    expect(rows.some((row) => row.id === 'tools:tell-me')).toBe(false);
  });

  it('does not offer the "new" of the workspace you are already in', () => {
    expect(isOfferedInMode('spreadsheet', 'file:new-spreadsheet')).toBe(false);
    expect(isOfferedInMode('presentation', 'file:new-presentation')).toBe(false);
    expect(isOfferedInMode('spreadsheet', 'file:new-presentation')).toBe(true);
    expect(isOfferedInMode('presentation', 'file:new-spreadsheet')).toBe(true);
    expect(isOfferedInMode('document', 'file:new-spreadsheet')).toBe(true);
  });

  it('a provider row wins over a registry row with the same id (sheet:find exists in both)', () => {
    setLocale('en');
    const registry = productionRegistry();
    expect(registry.has('sheet:find')).toBe(true);
    const fake: PaletteEntry = { id: 'sheet:find', label: 'registry', category: 'view', keywords: '', enabled: true, meta: '', source: 'registry' };
    const rows = entriesForMode('spreadsheet', [fake], providerEntriesFor('spreadsheet'));
    const finds = rows.filter((row) => row.id === 'sheet:find');
    expect(finds).toHaveLength(1);
    expect(finds[0].source).toBe('provider');
  });

  it('presents the workspace switchers from inside a workspace as "back to documents" and the other workspace', () => {
    setLocale('en');
    const sheet = registryEntriesFor('spreadsheet');
    const slide = registryEntriesFor('presentation');
    const find = (rows: PaletteEntry[], id: string) => rows.find((row) => row.id === id);
    expect(find(sheet, 'view:spreadsheet')?.label).toBe(t('hop.tellMeModes.backToDocuments'));
    expect(find(sheet, 'view:presentation')?.label).toBe(t('hop.tellMeModes.switchSlides'));
    expect(find(slide, 'view:presentation')?.label).toBe(t('hop.tellMeModes.backToDocuments'));
    expect(find(slide, 'view:spreadsheet')?.label).toBe(t('hop.tellMeModes.switchSheet'));
    // a readable category, never the raw id
    for (const row of [...sheet, ...slide]) {
      expect(row.meta, row.id).not.toBe(row.id);
      expect(row.meta, row.id).not.toMatch(/^[a-z]+:[a-z-]+$/);
    }
  });
});

describe('Tell Me modes: provider rows', () => {
  const def: ModeActionDef = { id: 'sheet:sort-asc', labelKey: 'hop.sheet.sortAsc', keywords: '정렬 sort', category: 'data', needs: 'data' };

  it('disables a row whose need is unmet and explains why, in both locales', () => {
    for (const locale of ['ko', 'en'] as const) {
      setLocale(locale);
      const blocked = providerEntry(def, NONE_MET, t);
      expect(blocked.enabled).toBe(false);
      expect(blocked.reason).toBe(t(ACTION_NEED_REASON_KEYS.data));
      expect(blocked.reason).not.toBe(ACTION_NEED_REASON_KEYS.data);
      const ok = providerEntry(def, () => true, t);
      expect(ok.enabled).toBe(true);
      expect(ok.reason).toBeUndefined();
    }
  });

  it('shows the shortcut, else a readable category, as meta, and never the raw id', () => {
    setLocale('en');
    const withShortcut = providerEntry({ ...def, shortcut: 'Ctrl+F', needs: undefined }, () => true, t);
    expect(withShortcut.meta).toBe('Ctrl+F');
    const without = providerEntry({ ...def, needs: undefined }, () => true, t);
    expect(without.meta).toBe(t(ACTION_CATEGORY_KEYS.data));
    expect(without.meta).not.toContain(':');
  });

  it('puts the id, category, label, shortcut and the ko+en keywords into the searchable text', () => {
    setLocale('en');
    const entry = providerEntry({ ...def, shortcut: 'Ctrl+F' }, () => true, t);
    for (const word of ['sheet sort asc', 'Ctrl+F', '정렬', 'sort']) expect(entry.keywords).toContain(word);
  });

  it('never marks a need-less row disabled, whatever the probe says', () => {
    const free = providerEntry({ ...def, needs: undefined }, NONE_MET, t);
    expect(free.enabled).toBe(true);
  });

  it('needs: every unmet need has a translated reason in both locales', () => {
    for (const locale of ['ko', 'en'] as const) {
      setLocale(locale);
      for (const key of Object.values(ACTION_NEED_REASON_KEYS)) expect(t(key), `${locale}/${key}`).not.toBe(key);
      for (const key of Object.values(ACTION_CATEGORY_KEYS)) expect(t(key), `${locale}/${key}`).not.toBe(key);
    }
  });
});

describe('Tell Me modes: suggestions and texts', () => {
  it.each(WORKSPACES)('%s: every suggested id resolves to a row of the palette', (mode) => {
    setLocale('en');
    const ids = new Set(paletteEntriesFor(mode).map((entry) => entry.id));
    const missing = TELL_ME_SUGGESTED_IDS_BY_MODE[mode].filter((id) => !ids.has(id));
    expect(missing, `suggested ids without a row in ${mode}`).toEqual([]);
    expect(new Set(TELL_ME_SUGGESTED_IDS_BY_MODE[mode]).size).toBe(TELL_ME_SUGGESTED_IDS_BY_MODE[mode].length);
  });

  it.each(WORKSPACES)('%s: a suggested id whose need is unmet is not suggested (it stays findable, disabled, with a reason)', (mode) => {
    setLocale('en');
    const rows = paletteEntriesFor(mode, NONE_MET);
    const dependent = TELL_ME_SUGGESTED_IDS_BY_MODE[mode].filter((id) => rows.find((row) => row.id === id)?.enabled === false);
    const idle = flattenSections(buildPaletteSections({ mode, query: '', entries: rows, recentIds: [] }));
    expect(idle.length).toBeGreaterThan(4);
    expect(idle.every((row) => row.enabled)).toBe(true);
    for (const id of dependent) {
      expect(idle.some((row) => row.id === id), `${id} must not be suggested`).toBe(false);
      expect(rows.find((row) => row.id === id)?.reason, `${id} needs a reason`).toBeTruthy();
    }
    if (mode === 'spreadsheet') expect(dependent).toContain('sheet:sort-asc');
  });

  it('has the document suggestions list intact and the registry knows every document suggestion', () => {
    const registry = productionRegistry();
    const unknown = TELL_ME_SUGGESTED_IDS_BY_MODE.document.filter((id) => !registry.has(id));
    expect(unknown).toEqual([]);
  });

  it('every workspace text key exists in both locales', () => {
    for (const locale of ['ko', 'en'] as const) {
      setLocale(locale);
      for (const mode of ['document', ...WORKSPACES] as const) {
        for (const [slot, key] of Object.entries(paletteTextKeys(mode))) expect(t(key), `${locale}/${mode}/${slot}`).not.toBe(key);
      }
    }
  });
});

describe('Tell Me modes: registry mirror', () => {
  it('every mode-agnostic id and every mode-aware id exists in the production registry', () => {
    const registry = productionRegistry();
    const missing = [...MODE_AGNOSTIC_COMMAND_IDS, ...MODE_AWARE_COMMAND_IDS.spreadsheet, ...MODE_AWARE_COMMAND_IDS.presentation].filter((id) => !registry.has(id));
    expect(missing).toEqual([]);
  });

  it('keeps the eight command groups of the runtime intact (no ninth group was added for Tell Me)', () => {
    // the group-count guard itself lives in command-runtime.test.ts; here: the Tell Me command is the single entry point
    const registry = productionRegistry();
    expect(registry.has('tools:tell-me')).toBe(true);
    expect(registry.get('tools:tell-me')?.shortcutLabel).toBe('Ctrl+K');
  });
});
