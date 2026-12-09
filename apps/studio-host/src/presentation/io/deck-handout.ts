/**
 * Deck -> handout document model (pure). The model is format-neutral; `deck-handout-docx.ts` turns it
 * into a `DocxDocument` that the existing DOCX workspace can hydrate, and callers may also render it
 * to HTML/print.
 *
 * Layout per slide (all optional parts are controlled by the options):
 *
 *   heading(2)  "3. Headline"
 *   image       slide thumbnail (scale depends on slidesPerPage)
 *   paragraph / list / table   slide text in reading order (charts become tables)
 *   heading(3)  "Notes" + one 'note' paragraph per notes line
 *
 * A `pageBreak` is emitted before every group of `slidesPerPage` slides except the first, so the
 * model never starts with a page break and a break is always followed by a heading.
 *
 * No user-visible words live here: the notes label and the "Slide N" fallback are passed in.
 */
import type { PresentationDeck, TextAlign } from '../model/slide-model';
import { chartTableRows, slideToContent, type ContentBlock } from '../model/slide-content';
import { collapseWhitespace, deckTitleWithoutExtension } from '../model/slide-text';

export type HandoutSlidesPerPage = 1 | 2 | 3 | 6;

export type HandoutBlock =
  | { kind: 'heading'; level: 1 | 2 | 3; text: string }
  | { kind: 'paragraph'; text: string; tone: 'normal' | 'strong' | 'note' }
  | { kind: 'list'; items: Array<{ text: string; level: number; ordered: boolean }> }
  | { kind: 'table'; rows: string[][]; aligns: Array<TextAlign | undefined>; headerRow: boolean }
  | { kind: 'image'; slideId: string; alt: string; /** Fraction of the printable width, 0..1. */ widthFraction: number }
  | { kind: 'pageBreak' };

export interface HandoutLabels {
  /** Heading above the speaker notes, e.g. "Notes". */
  notes: string;
  /** "Slide 3": used for untitled slides and image alt text. */
  slide?: (index1: number) => string;
}

export interface HandoutOptions {
  labels: HandoutLabels;
  includeNotes: boolean;
  /** Emit an image block per slide; the caller supplies the pixels at conversion time. */
  includeThumbnails: boolean;
  /** Slides per printed page (default 1). */
  slidesPerPage?: HandoutSlidesPerPage;
  /** Slide text (default true). Pass false for thumbnail-only sheets (typical for 3 or 6 per page). */
  includeContent?: boolean;
  /** Deck title as a level-1 heading (default true). */
  includeDeckTitle?: boolean;
  /** "3. Headline" (default true). */
  slideNumbers?: boolean;
}

const WIDTH_FRACTION: Record<HandoutSlidesPerPage, number> = { 1: 0.7, 2: 0.5, 3: 0.4, 6: 0.28 };

export function normalizeSlidesPerPage(value: number | undefined): HandoutSlidesPerPage {
  return value === 2 || value === 3 || value === 6 ? value : 1;
}

function paragraphsOf(text: string, tone: 'normal' | 'note'): HandoutBlock[] {
  return text.split(/\r?\n|\r/).map((l) => l.trim()).filter((l) => l !== '').map((line) => ({ kind: 'paragraph', text: line, tone }));
}

function contentBlocks(blocks: ContentBlock[]): HandoutBlock[] {
  const out: HandoutBlock[] = [];
  for (const b of blocks) {
    if (b.kind === 'paragraph') out.push(...paragraphsOf(b.text, 'normal'));
    else if (b.kind === 'listItem') {
      const item = { text: collapseWhitespace(b.text), level: b.level, ordered: b.ordered };
      const last = out[out.length - 1];
      if (last?.kind === 'list') last.items.push(item);
      else out.push({ kind: 'list', items: [item] });
    } else if (b.kind === 'table') {
      if (b.rows.length > 0) out.push({ kind: 'table', rows: b.rows, aligns: b.aligns, headerRow: b.headerRow });
    } else if (b.kind === 'chart') {
      if (b.title) out.push({ kind: 'paragraph', text: collapseWhitespace(b.title), tone: 'strong' });
      const rows = chartTableRows(b);
      if (rows) out.push({ kind: 'table', rows, aligns: ['left', ...b.series.map(() => 'right' as const)], headerRow: true });
    }
    // Pictures are not repeated in the handout (the thumbnail already shows them); decorative shapes are skipped.
  }
  return out;
}

export function buildHandoutModel(deck: PresentationDeck, options: HandoutOptions): HandoutBlock[] {
  const out: HandoutBlock[] = [];
  const perPage = normalizeSlidesPerPage(options.slidesPerPage);
  const title = collapseWhitespace(deckTitleWithoutExtension(deck));
  if ((options.includeDeckTitle ?? true) && title !== '') out.push({ kind: 'heading', level: 1, text: title });
  deck.slides.forEach((slide, i) => {
    const index1 = i + 1;
    if (i > 0 && i % perPage === 0) out.push({ kind: 'pageBreak' });
    const content = slideToContent(slide);
    const name = content.headline || options.labels.slide?.(index1) || '';
    const text = options.slideNumbers === false ? name : `${index1}. ${name}`.trim();
    out.push({ kind: 'heading', level: 2, text: text || String(index1) });
    if (options.includeThumbnails) {
      out.push({ kind: 'image', slideId: slide.id, alt: name || String(index1), widthFraction: WIDTH_FRACTION[perPage] });
    }
    if (options.includeContent ?? true) out.push(...contentBlocks(content.blocks));
    if (options.includeNotes && content.notes) {
      out.push({ kind: 'heading', level: 3, text: options.labels.notes }, ...paragraphsOf(content.notes, 'note'));
    }
  });
  return out;
}

export { handoutToDocxDocument, type HandoutDocxOptions, type HandoutImage } from './deck-handout-docx';
