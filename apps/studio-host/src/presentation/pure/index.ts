/**
 * Barrel for the pure (no DOM, no i18n, no I/O) slide-side logic. UI code imports from here; every
 * user-visible string reaches these modules as a parameter (labels), never as a literal.
 *
 *   find / replace   findInDeck, nextMatch, planReplace, planReplaceAll
 *   statistics       computeDeckStats, estimateTalkSeconds, formatMmSs
 *   speech           buildSlideSpeechUnits, buildSlideSpeechSegments
 *   export           deckToMarkdown, buildHandoutModel, handoutToDocxDocument
 *   import           buildDeckDraft(FromHeadings), deckDraftToDeck, tableElementFromSnapshot
 *   outline          flattenDeckToOutline, applyOutlineEdits, outline* keyboard helpers
 *   format painter   pickElementStyle, applyElementStyle
 */

export * from '../model/slide-find';
export {
  DEFAULT_CHARS_PER_MINUTE, DEFAULT_MIN_SECONDS_PER_SLIDE, DEFAULT_SECONDS_PER_VISUAL, DEFAULT_WORDS_PER_MINUTE,
  computeDeckStats, computeSlideStats, countText, emptyCounts, estimateTalkSeconds, estimateTalkSecondsRaw, formatMmSs,
} from '../model/slide-stats';
export type { DeckStats, ObjectCounts, SlideStats, TalkTimeOptions, TextCounts } from '../model/slide-stats';
export {
  DEFAULT_MAX_UNIT_CHARS, DEFAULT_MAX_UNITS, buildSlideSpeechSegments, buildSlideSpeechUnits, formatSpeechNumber,
} from '../model/slide-speech';
export type { SlideSpeechLabels, SlideSpeechOptions, SpeechPart, SpeechSegment } from '../model/slide-speech';

export { deckToMarkdown, slideToMarkdown } from '../io/deck-markdown';
export type { DeckMarkdownLabels, DeckMarkdownOptions } from '../io/deck-markdown';
export { buildHandoutModel, handoutToDocxDocument, normalizeSlidesPerPage } from '../io/deck-handout';
export type {
  HandoutBlock, HandoutDocxOptions, HandoutImage, HandoutLabels, HandoutOptions, HandoutSlidesPerPage,
} from '../io/deck-handout';

export { buildDeckDraft, buildDeckDraftFromHeadings, outlineItemsFromHeadings } from '../model/deck-from-outline';
export type {
  DeckDraft, DeckDraftOptions, DeckDraftSlide, DraftBullet, OutlineHeadingInput, OutlineParagraphInput, OutlineSourceItem,
} from '../model/deck-from-outline';
export { buildDraftSlide, createBodyElement, deckDraftToDeck, estimateLineCount, fitFontSize } from '../model/deck-draft-build';
export type { DraftBuildOptions, FitLine, FitOptions } from '../model/deck-draft-build';

export { MAX_OUTLINE_LEVEL, applyOutlineEdits, flattenDeckToOutline, normalizeNotesText } from '../model/slide-outline-model';
export type { ApplyOutlineOptions, ApplyOutlineResult, OutlineOptions, OutlineRow, OutlineRowKind } from '../model/slide-outline-model';
export {
  blockEnd, groupBounds, normalizeLevels, outlineEnter, outlineIndent, outlineMove, outlineOutdent, outlineRemove,
  outlineRemoveSlide, outlineSetText,
} from '../model/slide-outline-edit';
export type { OutlineEdit, RowKeyFactory } from '../model/slide-outline-edit';

export { applyElementStyle, canApplyElementStyle, pickElementStyle } from '../model/format-copy';
export type { BoxStyle, CellLook, ElementStyle, ParagraphStyle, RunStyle, TableStyle } from '../model/format-copy';

export {
  MAX_IMPORT_CELL_CHARS, MAX_IMPORT_COLS, MAX_IMPORT_ROWS, snapshotFromTableElement, tableElementFromSnapshot,
  tableFromSnapshotDetailed, updateTableElementFromSnapshot,
} from '../io/table-import';
export type { TableImportOptions, TableImportResult } from '../io/table-import';
