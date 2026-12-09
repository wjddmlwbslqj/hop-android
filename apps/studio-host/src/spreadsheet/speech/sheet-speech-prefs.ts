/**
 * Remembered read-aloud choices of the sheet (speed, range, voice, "keep reading when the selection changes"):
 * pure, the storage is injected and a broken / full / disabled storage never throws. A stored voice name is only a
 * preference: the engine falls back when the voice is gone. Same shape as the slide prefs, its own key.
 */
import type { PrefsStorageLike } from '../../presentation/model/speech-prefs';
import { clampRate } from '../../presentation/model/speech-session';
import type { SheetSpeechScope } from './sheet-speech-source';

export type { PrefsStorageLike };

export interface SheetSpeechPrefs {
  rate: number;
  scope: SheetSpeechScope;
  keepOnSelect: boolean;
  voiceName: string | null;
}

export const SHEET_SPEECH_PREFS_KEY = 'hop-sheet-speech-prefs';
export const DEFAULT_SHEET_SPEECH_PREFS: Readonly<SheetSpeechPrefs> = { rate: 1, scope: 'selection', keepOnSelect: false, voiceName: null };

const MAX_VOICE_NAME_CHARS = 200;

export function normalizeSheetSpeechPrefs(raw: unknown): SheetSpeechPrefs {
  if (typeof raw !== 'object' || raw === null || Array.isArray(raw)) return { ...DEFAULT_SHEET_SPEECH_PREFS };
  const r = raw as Record<string, unknown>;
  const voice = typeof r.voiceName === 'string' && r.voiceName !== '' && r.voiceName.length <= MAX_VOICE_NAME_CHARS ? r.voiceName : null;
  return {
    rate: typeof r.rate === 'number' ? clampRate(r.rate) : DEFAULT_SHEET_SPEECH_PREFS.rate,
    scope: r.scope === 'sheet' ? 'sheet' : 'selection',
    keepOnSelect: typeof r.keepOnSelect === 'boolean' ? r.keepOnSelect : DEFAULT_SHEET_SPEECH_PREFS.keepOnSelect,
    voiceName: voice,
  };
}

export function loadSheetSpeechPrefs(storage: PrefsStorageLike | null | undefined): SheetSpeechPrefs {
  try {
    const text = storage?.getItem(SHEET_SPEECH_PREFS_KEY);
    return normalizeSheetSpeechPrefs(text ? JSON.parse(text) : null);
  } catch {
    return { ...DEFAULT_SHEET_SPEECH_PREFS };
  }
}

export function saveSheetSpeechPrefs(storage: PrefsStorageLike | null | undefined, prefs: SheetSpeechPrefs): void {
  try {
    storage?.setItem(SHEET_SPEECH_PREFS_KEY, JSON.stringify(normalizeSheetSpeechPrefs(prefs)));
  } catch {
    // preferences are a convenience only
  }
}
