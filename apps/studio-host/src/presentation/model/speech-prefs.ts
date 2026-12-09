/**
 * Remembered read-aloud choices (speed, notes, voice), pure: storage is injected and a broken / full / disabled
 * storage never throws. A stored voice name is only a preference: the engine falls back when it is gone.
 */
import { clampRate } from './speech-session';

export interface SpeechPrefs {
  rate: number;
  includeNotes: boolean;
  voiceName: string | null;
}

export const SPEECH_PREFS_STORAGE_KEY = 'hop-slide-speech-prefs';
export const DEFAULT_SPEECH_PREFS: Readonly<SpeechPrefs> = { rate: 1, includeNotes: true, voiceName: null };

export interface PrefsStorageLike {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
}

const MAX_VOICE_NAME_CHARS = 200;

export function normalizeSpeechPrefs(raw: unknown): SpeechPrefs {
  if (typeof raw !== 'object' || raw === null || Array.isArray(raw)) return { ...DEFAULT_SPEECH_PREFS };
  const r = raw as Record<string, unknown>;
  const voice = typeof r.voiceName === 'string' && r.voiceName !== '' && r.voiceName.length <= MAX_VOICE_NAME_CHARS ? r.voiceName : null;
  return {
    rate: typeof r.rate === 'number' ? clampRate(r.rate) : DEFAULT_SPEECH_PREFS.rate,
    includeNotes: typeof r.includeNotes === 'boolean' ? r.includeNotes : DEFAULT_SPEECH_PREFS.includeNotes,
    voiceName: voice,
  };
}

export function loadSpeechPrefs(storage: PrefsStorageLike | null | undefined): SpeechPrefs {
  try {
    const text = storage?.getItem(SPEECH_PREFS_STORAGE_KEY);
    return normalizeSpeechPrefs(text ? JSON.parse(text) : null);
  } catch {
    return { ...DEFAULT_SPEECH_PREFS };
  }
}

export function saveSpeechPrefs(storage: PrefsStorageLike | null | undefined, prefs: SpeechPrefs): void {
  try {
    storage?.setItem(SPEECH_PREFS_STORAGE_KEY, JSON.stringify(normalizeSpeechPrefs(prefs)));
  } catch {
    // preferences are a convenience only
  }
}
