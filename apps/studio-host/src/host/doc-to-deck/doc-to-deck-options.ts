/**
 * Options of "Create slides from document" (pure). `normalizeDocToDeckOptions` is the single place that
 * clamps whatever the dialog (or a caller such as Tell Me) passes in.
 */
import { SLIDE_THEMES, type SlideThemeId } from '../../presentation/model/themes';

export interface DocToDeckOptions {
  /** Presentation title; '' = automatic (the only level-1 heading, else the document name). */
  title: string;
  /** Cover slide with the presentation title. */
  coverSlide: boolean;
  /** Level-1 headings become section slides. */
  sectionSlides: boolean;
  /** Copy the body paragraphs into the speaker notes of their slide. */
  notesFromBody: boolean;
  /** Numbered / bold lines found by the headings heuristics count as headings. */
  includeAutoHeadings: boolean;
  /** Bullets per slide before the text continues on a "Title (2)" slide. */
  maxBullets: number;
  themeId: SlideThemeId;
}

export const MIN_BULLETS_PER_SLIDE = 3;
export const MAX_BULLETS_PER_SLIDE = 8;
/** Hard limit of the builder; a longer document is cut and the preview says so. */
export const MAX_DECK_SLIDES = 200;
/** Title length the dialog accepts (the field is plain text; this only guards pathological input). */
export const MAX_TITLE_CHARS = 200;

export const DEFAULT_DOC_TO_DECK_OPTIONS: Readonly<DocToDeckOptions> = Object.freeze({
  title: '',
  coverSlide: true,
  sectionSlides: true,
  notesFromBody: false,
  includeAutoHeadings: true,
  maxBullets: 6,
  themeId: 'clean',
});

const THEME_IDS = new Set<string>(SLIDE_THEMES.map((theme) => theme.id));

function bool(value: unknown, fallback: boolean): boolean {
  return typeof value === 'boolean' ? value : fallback;
}

export function normalizeDocToDeckOptions(raw?: Partial<DocToDeckOptions> | null): DocToDeckOptions {
  const input: Partial<DocToDeckOptions> = typeof raw === 'object' && raw !== null ? raw : {};
  const defaults = DEFAULT_DOC_TO_DECK_OPTIONS;
  const bullets = Number(input.maxBullets);
  return {
    title: typeof input.title === 'string' ? Array.from(input.title).slice(0, MAX_TITLE_CHARS).join('') : defaults.title,
    coverSlide: bool(input.coverSlide, defaults.coverSlide),
    sectionSlides: bool(input.sectionSlides, defaults.sectionSlides),
    notesFromBody: bool(input.notesFromBody, defaults.notesFromBody),
    includeAutoHeadings: bool(input.includeAutoHeadings, defaults.includeAutoHeadings),
    maxBullets: Number.isFinite(bullets)
      ? Math.max(MIN_BULLETS_PER_SLIDE, Math.min(MAX_BULLETS_PER_SLIDE, Math.trunc(bullets)))
      : defaults.maxBullets,
    themeId: typeof input.themeId === 'string' && THEME_IDS.has(input.themeId) ? input.themeId : defaults.themeId,
  };
}
