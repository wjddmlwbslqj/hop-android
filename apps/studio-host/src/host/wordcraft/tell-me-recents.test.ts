import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { loadRecentTellMeIds, recordRecentTellMeId } from './tell-me-model';

function memoryStorage(): Storage & { dump: () => Record<string, string> } {
  const data = new Map<string, string>();
  return {
    get length() {
      return data.size;
    },
    clear: () => data.clear(),
    getItem: (key) => data.get(key) ?? null,
    key: (index) => [...data.keys()][index] ?? null,
    removeItem: (key) => void data.delete(key),
    setItem: (key, value) => void data.set(key, String(value)),
    dump: () => Object.fromEntries(data),
  };
}

describe('Tell Me recents are kept per workspace', () => {
  let storage: ReturnType<typeof memoryStorage>;

  beforeEach(() => {
    storage = memoryStorage();
    vi.stubGlobal('localStorage', storage);
  });
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it('keeps the document list under its historical key', () => {
    recordRecentTellMeId('edit:undo');
    expect(Object.keys(storage.dump())).toEqual(['hop.tellMe.recentIds']);
    expect(loadRecentTellMeIds('document')).toEqual(['edit:undo']);
    expect(loadRecentTellMeIds()).toEqual(['edit:undo']);
  });

  it('gives each workspace its own list, so a sheet command never shows up as a recent slide command', () => {
    recordRecentTellMeId('sheet:sort-asc', 'spreadsheet');
    recordRecentTellMeId('slide:new', 'presentation');
    recordRecentTellMeId('format:bold', 'document');
    expect(loadRecentTellMeIds('spreadsheet')).toEqual(['sheet:sort-asc']);
    expect(loadRecentTellMeIds('presentation')).toEqual(['slide:new']);
    expect(loadRecentTellMeIds('document')).toEqual(['format:bold']);
    expect(Object.keys(storage.dump()).sort()).toEqual(['hop.tellMe.recentIds', 'hop.tellMe.recentIds.presentation', 'hop.tellMe.recentIds.spreadsheet']);
  });

  it('moves a repeated id to the front and keeps at most five', () => {
    for (const id of ['a', 'b', 'c', 'd', 'e', 'f']) recordRecentTellMeId(id, 'spreadsheet');
    expect(loadRecentTellMeIds('spreadsheet')).toEqual(['f', 'e', 'd', 'c', 'b']);
    recordRecentTellMeId('c', 'spreadsheet');
    expect(loadRecentTellMeIds('spreadsheet')).toEqual(['c', 'f', 'e', 'd', 'b']);
  });

  it('survives corrupted or hostile stored values', () => {
    storage.setItem('hop.tellMe.recentIds.spreadsheet', '{not json');
    expect(loadRecentTellMeIds('spreadsheet')).toEqual([]);
    storage.setItem('hop.tellMe.recentIds.spreadsheet', JSON.stringify({ a: 1 }));
    expect(loadRecentTellMeIds('spreadsheet')).toEqual([]);
    storage.setItem('hop.tellMe.recentIds.spreadsheet', JSON.stringify(['ok', 7, null, { x: 1 }, 'also']));
    expect(loadRecentTellMeIds('spreadsheet')).toEqual(['ok', 'also']);
  });

  it('does not throw when storage is full or unavailable', () => {
    const broken = memoryStorage();
    broken.setItem = () => {
      throw new Error('quota');
    };
    vi.stubGlobal('localStorage', broken);
    expect(() => recordRecentTellMeId('x', 'presentation')).not.toThrow();
    vi.stubGlobal('localStorage', undefined);
    expect(loadRecentTellMeIds('presentation')).toEqual([]);
    expect(() => recordRecentTellMeId('x', 'presentation')).not.toThrow();
  });
});
