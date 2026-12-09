/**
 * Document -> deck: options -> draft -> preview view-model -> `PresentationDeck` (pure, no DOM, no i18n).
 *
 * `createDeckFromDocument(input, options)` is the whole flow without the dialog and without the hand-over, so
 * the dialog, Tell Me and tests share one code path. User-visible words arrive as `labels`.
 */
import {
  buildDeckDraft, deckDraftToDeck, type DeckDraft, type DeckDraftSlide,
} from '../../presentation/pure';
import { fileNameWithinLimit } from '../../presentation/io/file-name';
import type { PresentationDeck } from '../../presentation/model/slide-model';
import { collapseWhitespace } from '../../presentation/model/slide-text';
import type { DocOutlineSource } from '../bridges/doc-outline-source';
import { prepareItems, type DocHeadingCounts, type DocStructure } from './doc-to-deck-items';
import { MAX_DECK_SLIDES, normalizeDocToDeckOptions, type DocToDeckOptions } from './doc-to-deck-options';

export interface DocToDeckLabels {
  /** Title of the slide that holds text before the first heading / under the title heading. */
  intro: string;
  /** Title of paragraph group n (1-based) when the document has no headings. */
  chunkTitle: (n: number) => string;
  /** Used when neither a heading nor a file name gives a title. */
  untitled: string;
}

export interface DocToDeckInput {
  source: DocOutlineSource;
  /** Name of the open document (with or without extension). */
  fileName: string;
  lang: 'ko' | 'en';
  labels: DocToDeckLabels;
}

export type DeckNotice =
  | { code: 'no-headings'; severity: 'info' }
  | { code: 'level3-promoted'; severity: 'info' }
  | { code: 'capped-paragraphs'; severity: 'warn'; scanned: number; total: number }
  | { code: 'capped-chars'; severity: 'warn' }
  | { code: 'capped-paragraph-text'; severity: 'warn' }
  | { code: 'truncated-slides'; severity: 'warn'; max: number };

export interface DeckPreviewSlide {
  kind: DeckDraftSlide['kind'];
  title: string;
  bullets: number;
  hasNotes: boolean;
}

export interface DeckPreview {
  structure: DocStructure;
  /** Presentation title as it will be used. */
  title: string;
  /** Title used when the title field is empty (what the dialog pre-fills). */
  defaultTitle: string;
  slideCount: number;
  bulletCount: number;
  /** The first `MAX_PREVIEW_ROWS` slides. */
  slides: DeckPreviewSlide[];
  hiddenSlides: number;
  counts: DocHeadingCounts;
  notices: DeckNotice[];
}

export interface DeckPlan {
  options: DocToDeckOptions;
  draft: DeckDraft;
  preview: DeckPreview;
}

export type CreateDeckResult =
  | { ok: true; deck: PresentationDeck; name: string; preview: DeckPreview }
  | { ok: false; reason: 'empty'; preview: DeckPreview };

/** Rows of the dialog's preview list; the rest is summarised as "and n more". */
export const MAX_PREVIEW_ROWS = 150;
const KNOWN_EXTENSION_RE = /\.(hwpx?|docx?|md|txt|odt|rtf)$/i;

/** "C:\\docs\\Plan.v2.hwpx" -> "Plan.v2". Never throws; may return ''. */
export function documentStem(fileName: string): string {
  const base = fileName.split(/[\\/]/).pop() ?? '';
  return collapseWhitespace(base.replace(KNOWN_EXTENSION_RE, ''));
}

/** A cross-platform safe ".pptx" name for `title` (shared sanitizer, 255 bytes at most), or '' when nothing usable is left. */
export function safeDeckFileName(title: string): string {
  return fileNameWithinLimit(title, '', 'pptx');
}

interface TitleChoice {
  /** Value for the builder's `title` option; undefined lets it use the only level-1 heading. */
  builderTitle: string | undefined;
  shown: string;
  defaultTitle: string;
}

function chooseTitle(typedRaw: string, soleLevel1: string | null, input: DocToDeckInput, options: DocToDeckOptions): TitleChoice {
  const defaultTitle = soleLevel1 ?? (documentStem(input.fileName) || collapseWhitespace(input.labels.untitled));
  const typed = collapseWhitespace(typedRaw);
  const shown = typed === '' ? defaultTitle : typed;
  // The builder consumes the only level-1 heading as the title, but only when a cover slide shows it;
  // otherwise that heading stays a normal section slide and the title merely names the deck.
  const useHeading = soleLevel1 !== null && shown === soleLevel1 && options.coverSlide;
  return { builderTitle: useHeading ? undefined : shown, shown, defaultTitle };
}

function noticesFor(
  input: DocToDeckInput, structure: DocStructure, promoted: boolean, draft: DeckDraft,
): DeckNotice[] {
  const { capped, paragraphsScanned, paragraphsTotal } = input.source;
  const notices: DeckNotice[] = [];
  if (structure === 'paragraphs') notices.push({ code: 'no-headings', severity: 'info' });
  if (promoted) notices.push({ code: 'level3-promoted', severity: 'info' });
  if (capped.paragraphs || capped.time) {
    notices.push({ code: 'capped-paragraphs', severity: 'warn', scanned: paragraphsScanned, total: paragraphsTotal });
  }
  if (capped.chars) notices.push({ code: 'capped-chars', severity: 'warn' });
  if (capped.paragraphText) notices.push({ code: 'capped-paragraph-text', severity: 'warn' });
  if (draft.truncated) notices.push({ code: 'truncated-slides', severity: 'warn', max: MAX_DECK_SLIDES });
  return notices;
}

/** Everything the dialog shows, without building the deck. */
export function planDeckDraft(input: DocToDeckInput, optionsIn: Partial<DocToDeckOptions> = {}): DeckPlan {
  const options = normalizeDocToDeckOptions(optionsIn);
  const prepared = prepareItems(input.source.entries, {
    includeAutoHeadings: options.includeAutoHeadings,
    maxBullets: options.maxBullets,
    chunkTitle: input.labels.chunkTitle,
  });
  const title = chooseTitle(options.title, prepared.soleLevel1, input, options);
  // A document without text must not turn into a lone cover slide made of the file name.
  const draft: DeckDraft =
    prepared.structure === 'empty'
      ? { title: title.shown, slides: [], truncated: false }
      : buildDeckDraft(prepared.items, {
          title: title.builderTitle,
          labels: { intro: collapseWhitespace(input.labels.intro) || title.shown },
          maxBullets: options.maxBullets,
          maxSlides: MAX_DECK_SLIDES,
          notesFromBody: options.notesFromBody,
          coverSlide: options.coverSlide,
          sectionSlides: options.sectionSlides,
        });
  const slides: DeckPreviewSlide[] = draft.slides.slice(0, MAX_PREVIEW_ROWS).map((slide) => ({
    kind: slide.kind,
    title: slide.title,
    bullets: slide.bullets.length,
    hasNotes: slide.notes !== '',
  }));
  const preview: DeckPreview = {
    structure: prepared.structure,
    title: draft.title || title.shown,
    defaultTitle: title.defaultTitle,
    slideCount: draft.slides.length,
    bulletCount: draft.slides.reduce((sum, slide) => sum + slide.bullets.length, 0),
    slides,
    hiddenSlides: Math.max(0, draft.slides.length - slides.length),
    counts: prepared.counts,
    notices: noticesFor(input, prepared.structure, prepared.level3Promoted, draft),
  };
  return { options, draft, preview };
}

/** Builds the deck draft for `input` and turns it into a `PresentationDeck` (never an empty one). */
export function createDeckFromDocument(input: DocToDeckInput, optionsIn: Partial<DocToDeckOptions> = {}): CreateDeckResult {
  const { options, draft, preview } = planDeckDraft(input, optionsIn);
  if (draft.slides.length === 0) return { ok: false, reason: 'empty', preview };
  const name = safeDeckFileName(preview.title);
  const deck = deckDraftToDeck(draft, { lang: input.lang, themeId: options.themeId, fileName: name === '' ? undefined : name });
  return { ok: true, deck, name: deck.title, preview };
}
