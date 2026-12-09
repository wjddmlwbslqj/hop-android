/**
 * Remembered dialog choices (theme, bullets per slide, the check boxes). The title is never stored, and
 * nothing here ever touches document content.
 */
import { normalizeDocToDeckOptions, type DocToDeckOptions } from './doc-to-deck-options';

export interface PrefsStorage {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
}

const STORAGE_KEY = 'hop-doc-to-deck-options';
/** Same switch as the headings panel ("detect numbered / bold lines as headings"). */
const AUTO_HEADINGS_KEY = 'hop.headings.autoDetect';
const STORED_KEYS = ['coverSlide', 'sectionSlides', 'notesFromBody', 'includeAutoHeadings', 'maxBullets', 'themeId'] as const;

/** Only the keys that were actually stored come back, each one validated; everything else stays default. */
export function loadDocToDeckPrefs(storage: PrefsStorage | null | undefined): Partial<DocToDeckOptions> {
  const prefs: Record<string, unknown> = {};
  if (!storage) return prefs;
  try {
    if (storage.getItem(AUTO_HEADINGS_KEY) === 'false') prefs.includeAutoHeadings = false;
    const raw = storage.getItem(STORAGE_KEY);
    const parsed: unknown = raw ? JSON.parse(raw) : null;
    if (typeof parsed === 'object' && parsed !== null && !Array.isArray(parsed)) {
      const clean = normalizeDocToDeckOptions(parsed as Partial<DocToDeckOptions>);
      for (const key of STORED_KEYS) if (key in parsed) prefs[key] = clean[key];
    }
  } catch {
    // Corrupt or unavailable storage: start from the defaults.
  }
  return prefs as Partial<DocToDeckOptions>;
}

export function saveDocToDeckPrefs(storage: PrefsStorage | null | undefined, options: DocToDeckOptions): void {
  if (!storage) return;
  try {
    const stored: Record<string, unknown> = {};
    for (const key of STORED_KEYS) stored[key] = options[key];
    storage.setItem(STORAGE_KEY, JSON.stringify(stored));
  } catch {
    // Quota / private mode: the choice just is not remembered.
  }
}
