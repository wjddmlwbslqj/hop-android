/**
 * Deck draft -> PresentationDeck (pure, uses the slide factories).
 *
 * FACTORY-ORDER CONTRACT (guarded by deck-draft-build.test.ts): `createSlideFromLayout` returns text
 * elements in this order, and this module fills them by position, never by name or language:
 *
 *   'title'         -> [Title, Subtitle]
 *   'section'       -> [Section title, Summary]
 *   'title-content' -> [Title, Body]
 *
 * Placeholder text that the draft does not replace is removed (empty subtitle/summary/body elements are
 * dropped so no sample text such as "Click to edit" ever leaks into a generated deck).
 */
import {
  aspectDimensionsPt, createBlankDeck, createSlideFromLayout, type PresentationDeck, type Slide, type SlideAspectRatio,
  type SlideLayoutKind, type TextElement, type TextParagraph,
} from './slide-model';
import { fileNameWithinLimit } from '../io/file-name';
import { getSlideTheme, type SlideThemeId } from './themes';
import type { DeckDraft, DeckDraftSlide, DraftBullet } from './deck-from-outline';

export interface DraftBuildOptions {
  lang: 'ko' | 'en';
  themeId?: SlideThemeId;
  aspectRatio?: SlideAspectRatio;
  /** File name for the new deck ("x.pptx"). Default: derived from the draft title, else the factory default. */
  fileName?: string;
}

// ---------------------------------------------------------------------------------------------
// Font fitting
// ---------------------------------------------------------------------------------------------

const PAD_X_PT = 8;
const PAD_Y_PT = 4;
const BULLET_INDENT_PT = 22;
const LEVEL_INDENT_PT = 26;

/** Approximate advance width in em: full-width CJK 1.0, spaces 0.3, other glyphs 0.55. */
function emWidth(ch: string): number {
  const cp = ch.codePointAt(0) ?? 0;
  if (cp === 0x20 || cp === 0xa0 || cp === 0x09) return 0.3;
  const wide = (cp >= 0x1100 && cp <= 0x11ff) || (cp >= 0x2e80 && cp <= 0xd7ff) || (cp >= 0xf900 && cp <= 0xfaff) || (cp >= 0xff00 && cp <= 0xffef) || cp >= 0x20000;
  return wide ? 1 : 0.55;
}

export function estimateLineCount(text: string, fontSizePt: number, widthPt: number): number {
  const avail = Number.isFinite(widthPt) ? Math.max(fontSizePt, widthPt) : fontSizePt;
  let em = 0;
  for (const ch of text) em += emWidth(ch);
  return Math.max(1, Math.ceil((em * fontSizePt * 1.04) / avail));
}

export interface FitLine { text: string; indentPt: number }
export interface FitOptions { maxPt: number; minPt: number; lineHeight?: number }

/** Largest whole font size in [minPt, maxPt] at which the lines fit the box; minPt when none does. */
export function fitFontSize(lines: readonly FitLine[], box: { w: number; h: number }, opts: FitOptions): number {
  const lh = opts.lineHeight ?? 1.25;
  const maxPt = Math.max(1, Math.trunc(opts.maxPt));
  const minPt = Math.max(1, Math.min(maxPt, Math.trunc(opts.minPt)));
  for (let size = maxPt; size > minPt; size -= 1) {
    let height = PAD_Y_PT * 2 + Math.max(0, lines.length - 1) * size * 0.3;
    for (const line of lines) height += estimateLineCount(line.text, size, box.w - PAD_X_PT * 2 - line.indentPt) * size * lh;
    if (height <= box.h) return size;
  }
  return minPt;
}

function bulletIndent(b: DraftBullet): number {
  return BULLET_INDENT_PT + (b.level > 0 ? LEVEL_INDENT_PT : 0);
}

// ---------------------------------------------------------------------------------------------
// Slide construction
// ---------------------------------------------------------------------------------------------

function withText(el: TextElement, text: string, minPt: number): TextElement {
  const template = el.paragraphs[0]?.runs[0];
  const size = fitFontSize([{ text, indentPt: 0 }], el, { maxPt: template?.fontSize ?? 28, minPt });
  const para: TextParagraph = { ...el.paragraphs[0], runs: [{ ...template, text, fontSize: size }] };
  return { ...el, paragraphs: [para] };
}

function withBullets(el: TextElement, bullets: readonly DraftBullet[]): TextElement {
  const template = el.paragraphs[0];
  const run = template?.runs[0];
  const size = fitFontSize(bullets.map((b) => ({ text: b.text, indentPt: bulletIndent(b) })), el, { maxPt: run?.fontSize ?? 20, minPt: 12 });
  const paragraphs: TextParagraph[] = bullets.map((b) => ({
    ...template, bullet: 'bullet', ...(b.level > 0 ? { level: b.level } : {}), runs: [{ ...run, text: b.text, fontSize: b.level > 0 ? Math.max(10, size - 2) : size }],
  }));
  return { ...el, paragraphs };
}

function layoutOf(kind: DeckDraftSlide['kind']): SlideLayoutKind {
  return kind === 'title' ? 'title' : kind === 'section' ? 'section' : 'title-content';
}

/** One slide from a draft slide, sized for `deck` (theme, width, height) and named in `lang`. */
export function buildDraftSlide(d: DeckDraftSlide, deck: Pick<PresentationDeck, 'themeId' | 'slideWidthPt' | 'slideHeightPt'>, lang: 'ko' | 'en'): Slide {
  const slide = createSlideFromLayout(layoutOf(d.kind), getSlideTheme(deck.themeId), lang, deck.slideWidthPt, deck.slideHeightPt);
  const texts = slide.elements.filter((e): e is TextElement => e.kind === 'text');
  const [first, second] = texts;
  const replace = new Map<string, TextElement | null>();
  if (first) replace.set(first.id, withText(first, d.title, d.kind === 'content' ? 18 : 22));
  if (second) {
    if (d.kind === 'content') replace.set(second.id, d.bullets.length > 0 ? withBullets(second, d.bullets) : null);
    else replace.set(second.id, d.subtitle !== '' ? withText(second, d.subtitle, 12) : null);
  }
  slide.elements = slide.elements.flatMap((e) => {
    if (!replace.has(e.id)) return [e];
    const next = replace.get(e.id);
    return next ? [next] : [];
  });
  slide.title = d.title;
  slide.notes = d.notes;
  return slide;
}

/**
 * A body text box with the factory geometry and typography for `bullets` (null when there are none),
 * for slides that have no body yet. `zIndex` should be above the slide's existing elements.
 */
export function createBodyElement(
  deck: Pick<PresentationDeck, 'themeId' | 'slideWidthPt' | 'slideHeightPt'>, lang: 'ko' | 'en', bullets: readonly DraftBullet[], zIndex: number,
): TextElement | null {
  if (bullets.length === 0) return null;
  const draft: DeckDraftSlide = { kind: 'content', title: ' ', subtitle: '', bullets: [...bullets], notes: '', sourceIndex: -1 };
  const body = buildDraftSlide(draft, deck, lang).elements.filter((e): e is TextElement => e.kind === 'text')[1];
  return body ? { ...body, zIndex } : null;
}

/**
 * Builds a new deck from a draft. An empty draft keeps the factory's single starter slide so the result
 * is always a valid, editable deck.
 */
export function deckDraftToDeck(draft: DeckDraft, options: DraftBuildOptions): PresentationDeck {
  const deck = createBlankDeck(options.lang, options.fileName ?? (fileNameWithinLimit(draft.title, '', 'pptx') || undefined));
  const theme = getSlideTheme(options.themeId);
  deck.themeId = theme.id;
  if (options.aspectRatio) {
    const dims = aspectDimensionsPt(options.aspectRatio);
    Object.assign(deck, { aspectRatio: options.aspectRatio, slideWidthPt: dims.widthPt, slideHeightPt: dims.heightPt });
  }
  if (draft.slides.length > 0) deck.slides = draft.slides.map((s) => buildDraftSlide(s, deck, options.lang));
  deck.activeSlideIndex = 0;
  return deck;
}
