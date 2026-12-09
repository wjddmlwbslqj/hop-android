import { describe, expect, it } from 'vitest';
import {
  DEFAULT_SPEECH_PREFS, loadSpeechPrefs, normalizeSpeechPrefs, saveSpeechPrefs, SPEECH_PREFS_STORAGE_KEY,
  type PrefsStorageLike,
} from './speech-prefs';

function memoryStorage(initial?: string): PrefsStorageLike & { value: string | null } {
  const box = { value: initial ?? null };
  return {
    get value() { return box.value; },
    getItem: () => box.value,
    setItem: (_key, value) => { box.value = value; },
  };
}

describe('speech prefs', () => {
  it('falls back to the defaults for missing, malformed or non-object input', () => {
    expect(normalizeSpeechPrefs(null)).toEqual(DEFAULT_SPEECH_PREFS);
    expect(normalizeSpeechPrefs('x')).toEqual(DEFAULT_SPEECH_PREFS);
    expect(normalizeSpeechPrefs([1, 2])).toEqual(DEFAULT_SPEECH_PREFS);
    expect(loadSpeechPrefs(memoryStorage('{not json'))).toEqual(DEFAULT_SPEECH_PREFS);
    expect(loadSpeechPrefs(null)).toEqual(DEFAULT_SPEECH_PREFS);
  });

  it('clamps the rate and rejects wrong field types one by one', () => {
    expect(normalizeSpeechPrefs({ rate: 99, includeNotes: 'yes', voiceName: 5 })).toEqual({ rate: 3, includeNotes: true, voiceName: null });
    expect(normalizeSpeechPrefs({ rate: 0.01 }).rate).toBe(0.5);
    expect(normalizeSpeechPrefs({ rate: Number.NaN }).rate).toBe(1);
  });

  it('drops an empty or absurdly long voice name', () => {
    expect(normalizeSpeechPrefs({ voiceName: '' }).voiceName).toBeNull();
    expect(normalizeSpeechPrefs({ voiceName: 'x'.repeat(500) }).voiceName).toBeNull();
    expect(normalizeSpeechPrefs({ voiceName: 'Yuna' }).voiceName).toBe('Yuna');
  });

  it('round-trips through storage and never throws when storage does', () => {
    const storage = memoryStorage();
    saveSpeechPrefs(storage, { rate: 1.5, includeNotes: false, voiceName: 'Yuna' });
    expect(JSON.parse(storage.value as string)).toEqual({ rate: 1.5, includeNotes: false, voiceName: 'Yuna' });
    expect(loadSpeechPrefs(storage)).toEqual({ rate: 1.5, includeNotes: false, voiceName: 'Yuna' });
    const broken: PrefsStorageLike = { getItem: () => { throw new Error('denied'); }, setItem: () => { throw new Error('full'); } };
    expect(() => saveSpeechPrefs(broken, DEFAULT_SPEECH_PREFS)).not.toThrow();
    expect(loadSpeechPrefs(broken)).toEqual(DEFAULT_SPEECH_PREFS);
    expect(SPEECH_PREFS_STORAGE_KEY).toBe('hop-slide-speech-prefs');
  });
});
