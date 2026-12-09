import { describe, expect, it } from 'vitest';
import {
  DEFAULT_EXPORT_OPTIONS, EXPORT_OPTIONS_STORAGE_KEY, defaultContentFor, loadExportOptions, normalizeExportOptions, saveExportOptions,
  type StorageLike,
} from './export-options';

const memory = (initial: Record<string, string> = {}): StorageLike & { data: Record<string, string> } => {
  const data = { ...initial };
  return { data, getItem: (k) => data[k] ?? null, setItem: (k, v) => { data[k] = v; } };
};

describe('normalizeExportOptions', () => {
  it('returns the defaults for anything that is not a record', () => {
    for (const bad of [null, undefined, 5, 'x', [], true]) expect(normalizeExportOptions(bad)).toEqual(DEFAULT_EXPORT_OPTIONS);
  });

  it('keeps valid values and replaces invalid ones field by field', () => {
    const out = normalizeExportOptions({
      format: 'handout',
      markdown: { includeNotes: false, withImages: 'yes' },
      handout: { slidesPerPage: 6, includeNotes: 0, includeContent: true },
    });
    expect(out.format).toBe('handout');
    expect(out.markdown).toEqual({ includeNotes: false, withImages: false });
    expect(out.handout).toEqual({ slidesPerPage: 6, includeNotes: true, includeContent: true });
  });

  it('rejects unknown formats and slides-per-page values', () => {
    const out = normalizeExportOptions({ format: 'pdf', handout: { slidesPerPage: 4 } });
    expect(out.format).toBe('markdown');
    expect(out.handout.slidesPerPage).toBe(1);
  });

  it('defaults the slide text off for dense layouts when nothing was stored', () => {
    expect(normalizeExportOptions({ handout: { slidesPerPage: 3 } }).handout.includeContent).toBe(false);
    expect(normalizeExportOptions({ handout: { slidesPerPage: 2 } }).handout.includeContent).toBe(true);
    expect(defaultContentFor(6)).toBe(false);
  });

  it('never shares nested objects with the defaults', () => {
    const a = normalizeExportOptions(null);
    a.markdown.includeNotes = false;
    expect(DEFAULT_EXPORT_OPTIONS.markdown.includeNotes).toBe(true);
  });
});

describe('storage', () => {
  it('round-trips and survives garbage, missing and throwing storage', () => {
    const store = memory();
    const options = normalizeExportOptions({ format: 'png-zip', markdown: { withImages: true } });
    saveExportOptions(store, options);
    expect(loadExportOptions(store)).toEqual(options);
    expect(loadExportOptions(memory({ [EXPORT_OPTIONS_STORAGE_KEY]: '{not json' }))).toEqual(DEFAULT_EXPORT_OPTIONS);
    expect(loadExportOptions(null)).toEqual(DEFAULT_EXPORT_OPTIONS);
    const hostile: StorageLike = { getItem: () => { throw new Error('denied'); }, setItem: () => { throw new Error('quota'); } };
    expect(loadExportOptions(hostile)).toEqual(DEFAULT_EXPORT_OPTIONS);
    expect(() => saveExportOptions(hostile, options)).not.toThrow();
  });

  it('stores only normalised data', () => {
    const store = memory();
    saveExportOptions(store, { ...DEFAULT_EXPORT_OPTIONS, format: 'zip' as never });
    expect(JSON.parse(store.data[EXPORT_OPTIONS_STORAGE_KEY]).format).toBe('markdown');
  });
});
