import { describe, expect, it } from 'vitest';
import { setLocale } from '@/upstream/i18n';
import { flattenSections, buildPaletteSections } from './tell-me-palette';
import { ACTION_CATEGORY_KEYS, CATEGORY_PRIORITY, type WorkspaceMode } from './tell-me-modes';
import { rankTellMeMatches, type TellMeEntry } from './tell-me-model';
import { paletteEntriesFor } from './tell-me-test-fixtures';

/** What a person types and which rows must be among the first results, in either UI language. */
interface Case {
  mode: WorkspaceMode;
  query: string;
  /** the first row */
  first?: string;
  /** must appear within the first `within` rows */
  contains: string[];
  within?: number;
}

const CASES: Case[] = [
  { mode: 'spreadsheet', query: '정렬', first: 'sheet:sort-asc', contains: ['sheet:sort-asc', 'sheet:sort-desc'], within: 4 },
  { mode: 'spreadsheet', query: 'sort', first: 'sheet:sort-asc', contains: ['sheet:sort-asc', 'sheet:sort-desc'], within: 4 },
  { mode: 'spreadsheet', query: '차트', first: 'sheet:chart-column', contains: ['sheet:chart-column', 'sheet:chart-pie', 'sheet:chart-line', 'sheet:send-chart-to-slide'], within: 12 },
  { mode: 'spreadsheet', query: 'chart', first: 'sheet:chart-column', contains: ['sheet:chart-column', 'sheet:chart-pie', 'sheet:chart-line', 'sheet:send-chart-to-slide'], within: 12 },
  { mode: 'spreadsheet', query: '찾기', first: 'sheet:find', contains: ['sheet:find'], within: 3 },
  { mode: 'spreadsheet', query: 'find', first: 'sheet:find', contains: ['sheet:find'], within: 3 },
  { mode: 'spreadsheet', query: '표 보내기', contains: ['sheet:send-table-to-slide', 'sheet:send-table-to-doc'], within: 4 },
  { mode: 'spreadsheet', query: 'send table', contains: ['sheet:send-table-to-slide', 'sheet:send-table-to-doc'], within: 4 },
  { mode: 'spreadsheet', query: '발표', contains: ['sheet:send-table-to-slide'], within: 6 },
  { mode: 'spreadsheet', query: 'print', contains: ['sheet:print', 'sheet:print-selection'], within: 3 },
  { mode: 'spreadsheet', query: '인쇄', contains: ['sheet:print', 'sheet:print-selection'], within: 3 },
  { mode: 'presentation', query: '발표', first: 'slide:start-show', contains: ['slide:start-show', 'slide:start-current'], within: 2 },
  { mode: 'presentation', query: 'present', first: 'slide:start-show', contains: ['slide:start-show', 'slide:start-current'], within: 2 },
  { mode: 'presentation', query: 'slideshow', first: 'slide:start-show', contains: ['slide:start-show'], within: 1 },
  { mode: 'presentation', query: '슬라이드 쇼', contains: ['slide:start-show'], within: 2 },
  { mode: 'presentation', query: '찾기', contains: ['slide:find'], within: 3 },
  { mode: 'presentation', query: 'find', contains: ['slide:find'], within: 3 },
  { mode: 'presentation', query: '개요', contains: ['slide:outline'], within: 3 },
  { mode: 'presentation', query: 'outline', contains: ['slide:outline'], within: 3 },
  { mode: 'presentation', query: '내보내기', contains: ['slide:export-pptx', 'slide:export-markdown', 'slide:export-png-zip'], within: 10 },
  { mode: 'presentation', query: 'export', contains: ['slide:export-pptx', 'slide:export-markdown', 'slide:export-png-zip'], within: 10 },
  { mode: 'presentation', query: '새 슬라이드', contains: ['slide:new'], within: 2 },
  { mode: 'presentation', query: 'new slide', contains: ['slide:new'], within: 2 },
];

function topIds(mode: WorkspaceMode, query: string): string[] {
  const entries = paletteEntriesFor(mode);
  return flattenSections(buildPaletteSections({ mode, query, entries, recentIds: [] })).map((entry) => entry.id);
}

describe.each(['ko', 'en'] as const)('Tell Me ranking in %s', (locale) => {
  it.each(CASES)('$mode "$query"', ({ mode, query, first, contains, within = 6 }) => {
    setLocale(locale);
    const ids = topIds(mode, query);
    const head = ids.slice(0, within);
    for (const id of contains) expect(head, `"${query}" -> ${ids.slice(0, 12).join(', ')}`).toContain(id);
    if (first) expect(ids[0]).toBe(first);
  });
});

describe('Tell Me ranking: category priority and aliases', () => {
  it('every category has a place in the tie-break order, once', () => {
    expect([...CATEGORY_PRIORITY].sort()).toEqual(Object.keys(ACTION_CATEGORY_KEYS).sort());
  });

  it('an alias ranks like the start of a label, a plain keyword does not', () => {
    const named = (over: Partial<TellMeEntry>): TellMeEntry => ({ id: 'x', label: 'Stats', category: 'tools', keywords: 'stats present', ...over });
    const stats = named({ id: 'stats', label: 'Show presentation statistics' });
    const show = named({ id: 'show', label: 'Start slide show', keywords: 'present slide show', aliases: ['present'] });
    expect(rankTellMeMatches('present', [stats, show], 'order').map((e) => e.id)).toEqual(['show', 'stats']);
    expect(rankTellMeMatches('present', [stats, { ...show, aliases: undefined }], 'order').map((e) => e.id)).toEqual(['stats', 'show']);
    expect(rankTellMeMatches('PRESENT', [show], 'order')).toHaveLength(1);
    expect(rankTellMeMatches('resent', [{ ...show, keywords: '' }], 'order')).toHaveLength(0);
  });
});

describe('Tell Me ranking: a workspace query never finds a document-only command', () => {
  it.each([
    ['spreadsheet', 'undo'],
    ['spreadsheet', 'bold'],
    ['presentation', '굵게'],
    ['presentation', 'table'],
    ['presentation', 'footnote'],
    ['spreadsheet', 'word count'],
    ['presentation', 'headings'],
  ] as const)('%s "%s"', (mode, query) => {
    setLocale('en');
    const ids = topIds(mode, query);
    const documentOnly = ids.filter((id) => !id.startsWith(mode === 'spreadsheet' ? 'sheet:' : 'slide:') && !/^(file|view):/.test(id));
    expect(documentOnly).toEqual([]);
    expect(ids.filter((id) => id.startsWith('format:') || id.startsWith('edit:') || id === 'tools:word-count')).toEqual([]);
  });

  it('keeps the other workspace\'s commands out (no slide:* in the sheet, no sheet:* in the slides)', () => {
    setLocale('en');
    for (const query of ['sort', 'chart', 'find', 'export', 'print', 'new']) {
      expect(topIds('spreadsheet', query).filter((id) => id.startsWith('slide:')), `sheet "${query}"`).toEqual([]);
      expect(topIds('presentation', query).filter((id) => id.startsWith('sheet:')), `slide "${query}"`).toEqual([]);
    }
  });

  it('finds the workspace switcher from either side', () => {
    setLocale('ko');
    expect(topIds('spreadsheet', '슬라이드')).toContain('view:presentation');
    expect(topIds('presentation', '시트')).toContain('view:spreadsheet');
    expect(topIds('spreadsheet', '문서')).toContain('view:spreadsheet');
  });
});
