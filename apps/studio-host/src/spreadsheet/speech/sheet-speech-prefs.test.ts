import { describe, expect, it } from 'vitest';
import {
  DEFAULT_SHEET_SPEECH_PREFS,
  SHEET_SPEECH_PREFS_KEY,
  loadSheetSpeechPrefs,
  normalizeSheetSpeechPrefs,
  saveSheetSpeechPrefs,
  type PrefsStorageLike,
} from './sheet-speech-prefs';

function memoryStorage(initial: Record<string, string> = {}): PrefsStorageLike & { data: Record<string, string> } {
  const data = { ...initial };
  return { data, getItem: (k) => data[k] ?? null, setItem: (k, v) => { data[k] = v; } };
}

describe('sheet speech prefs', () => {
  it('round-trips a valid choice', () => {
    const storage = memoryStorage();
    saveSheetSpeechPrefs(storage, { rate: 1.5, scope: 'sheet', keepOnSelect: true, voiceName: 'Fake Yuna' });
    expect(loadSheetSpeechPrefs(storage)).toEqual({ rate: 1.5, scope: 'sheet', keepOnSelect: true, voiceName: 'Fake Yuna' });
    expect(SHEET_SPEECH_PREFS_KEY).toBe('hop-sheet-speech-prefs');
  });

  it('falls back to the defaults for missing, broken or hostile storage', () => {
    expect(loadSheetSpeechPrefs(null)).toEqual(DEFAULT_SHEET_SPEECH_PREFS);
    expect(loadSheetSpeechPrefs(memoryStorage())).toEqual(DEFAULT_SHEET_SPEECH_PREFS);
    expect(loadSheetSpeechPrefs(memoryStorage({ [SHEET_SPEECH_PREFS_KEY]: '{not json' }))).toEqual(DEFAULT_SHEET_SPEECH_PREFS);
    expect(loadSheetSpeechPrefs(memoryStorage({ [SHEET_SPEECH_PREFS_KEY]: '[1,2]' }))).toEqual(DEFAULT_SHEET_SPEECH_PREFS);
    const throwing: PrefsStorageLike = { getItem: () => { throw new Error('denied'); }, setItem: () => { throw new Error('full'); } };
    expect(loadSheetSpeechPrefs(throwing)).toEqual(DEFAULT_SHEET_SPEECH_PREFS);
    expect(() => saveSheetSpeechPrefs(throwing, DEFAULT_SHEET_SPEECH_PREFS)).not.toThrow();
  });

  it('normalizes every field on its own', () => {
    expect(normalizeSheetSpeechPrefs({ rate: 99, scope: 'nope', keepOnSelect: 'yes', voiceName: 42 })).toEqual({
      rate: 3, scope: 'selection', keepOnSelect: false, voiceName: null,
    });
    expect(normalizeSheetSpeechPrefs({ rate: -4 }).rate).toBe(0.5);
    expect(normalizeSheetSpeechPrefs({ voiceName: 'x'.repeat(201) }).voiceName).toBeNull();
    expect(normalizeSheetSpeechPrefs({ voiceName: '' }).voiceName).toBeNull();
    expect(normalizeSheetSpeechPrefs({ scope: 'sheet' }).scope).toBe('sheet');
  });

  it('does not let prototype-pollution keys through', () => {
    const polluted = JSON.parse('{"__proto__":{"rate":9},"rate":2,"constructor":{"scope":"sheet"}}');
    const prefs = normalizeSheetSpeechPrefs(polluted);
    expect(prefs.rate).toBe(2);
    expect(prefs.scope).toBe('selection');
    expect(Object.keys(prefs).sort()).toEqual(['keepOnSelect', 'rate', 'scope', 'voiceName']);
  });
});
