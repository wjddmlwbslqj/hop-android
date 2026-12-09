/**
 * Options of the slide export dialog (pure): the three formats, their defaults, a strict normaliser for anything read
 * back from storage, and a storage wrapper that never throws (private mode, quota, foreign data).
 */
import { normalizeSlidesPerPage, type HandoutSlidesPerPage } from '../io/deck-handout';

export type ExportFormat = 'markdown' | 'handout' | 'png-zip';
export const EXPORT_FORMATS: readonly ExportFormat[] = ['markdown', 'handout', 'png-zip'];

export interface MarkdownExportOptions {
  includeNotes: boolean;
  /** thumbnails as files in a ZIP next to the .md */
  withImages: boolean;
}

export interface HandoutExportOptions {
  slidesPerPage: HandoutSlidesPerPage;
  includeNotes: boolean;
  /** slide text under each thumbnail; off by default for 3 / 6 per page (thumbnail sheets) */
  includeContent: boolean;
}

export interface SlideExportOptions {
  format: ExportFormat;
  markdown: MarkdownExportOptions;
  handout: HandoutExportOptions;
}

export const DEFAULT_EXPORT_OPTIONS: Readonly<SlideExportOptions> = {
  format: 'markdown',
  markdown: { includeNotes: true, withImages: false },
  handout: { slidesPerPage: 1, includeNotes: true, includeContent: true },
};

export const EXPORT_OPTIONS_STORAGE_KEY = 'hop-slide-export-options';

export interface StorageLike {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
}

const isRecord = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value);
const bool = (value: unknown, fallback: boolean): boolean => (typeof value === 'boolean' ? value : fallback);

/** Content on by default for 1-2 slides per page, off for the dense 3 / 6 layouts. */
export function defaultContentFor(perPage: HandoutSlidesPerPage): boolean {
  return perPage <= 2;
}

export function normalizeExportOptions(raw: unknown): SlideExportOptions {
  const d = DEFAULT_EXPORT_OPTIONS;
  if (!isRecord(raw)) return { format: d.format, markdown: { ...d.markdown }, handout: { ...d.handout } };
  const md = isRecord(raw.markdown) ? raw.markdown : {};
  const ho = isRecord(raw.handout) ? raw.handout : {};
  const format = EXPORT_FORMATS.find((f) => f === raw.format) ?? d.format;
  const perPage = normalizeSlidesPerPage(typeof ho.slidesPerPage === 'number' ? ho.slidesPerPage : undefined);
  return {
    format,
    markdown: { includeNotes: bool(md.includeNotes, d.markdown.includeNotes), withImages: bool(md.withImages, d.markdown.withImages) },
    handout: {
      slidesPerPage: perPage,
      includeNotes: bool(ho.includeNotes, d.handout.includeNotes),
      includeContent: bool(ho.includeContent, defaultContentFor(perPage)),
    },
  };
}

export function loadExportOptions(storage: StorageLike | null | undefined): SlideExportOptions {
  try {
    const text = storage?.getItem(EXPORT_OPTIONS_STORAGE_KEY);
    return normalizeExportOptions(text ? JSON.parse(text) : null);
  } catch {
    return normalizeExportOptions(null);
  }
}

export function saveExportOptions(storage: StorageLike | null | undefined, options: SlideExportOptions): void {
  try {
    storage?.setItem(EXPORT_OPTIONS_STORAGE_KEY, JSON.stringify(normalizeExportOptions(options)));
  } catch {
    // storage is a convenience only
  }
}
