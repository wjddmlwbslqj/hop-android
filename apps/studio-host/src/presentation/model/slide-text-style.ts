/**
 * Text style of a text box / shape as the ribbon, the inspector and the mobile action bar show and change it (pure).
 *
 *   readTextStyle(el)            -> the state the controls display (first run wins for the toggles; family / size say "mixed")
 *   applyFontFamily(el, family)  -> every run of every paragraph gets the family (mutates `el`; call after `beforeMutate`)
 *   applyFontSize(el, size)      -> same for the size
 *
 * Formatting is element-wide on purpose: the slide editor is a plain-text field, so there is no run selection to honour.
 */
import type { SlideElement, TextParagraph, TextRun } from './slide-model';

export const DEFAULT_FONT_FAMILY = '맑은 고딕';
/** What `changeFontSize` and the inline editor assume for a run without an explicit size. */
export const DEFAULT_FONT_SIZE = 18;
export const MIN_FONT_SIZE = 6;
export const MAX_FONT_SIZE = 200;
/** Sizes offered in the size list (the current size is added when it is not one of them). */
export const FONT_SIZE_CHOICES: readonly number[] = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96];

export interface TextStyleState {
  family: string;
  familyMixed: boolean;
  size: number;
  sizeMixed: boolean;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strikethrough: boolean;
}

type TextLike = Extract<SlideElement, { paragraphs: TextParagraph[] }>;

export function isTextStyled(el: SlideElement | null | undefined): el is TextLike {
  return Boolean(el) && (el!.kind === 'text' || el!.kind === 'shape');
}

function allRuns(el: TextLike): TextRun[] {
  return el.paragraphs.flatMap((p) => p.runs);
}

/** Runs that carry text; an element without any text uses all of its runs (an empty text box still has a style). */
function significantRuns(el: TextLike): TextRun[] {
  const runs = allRuns(el);
  const withText = runs.filter((r) => r.text.trim() !== '');
  return withText.length > 0 ? withText : runs;
}

const sizeOf = (r: TextRun): number => (typeof r.fontSize === 'number' && Number.isFinite(r.fontSize) && r.fontSize > 0 ? r.fontSize : DEFAULT_FONT_SIZE);
const familyOf = (r: TextRun): string => (typeof r.fontFamily === 'string' && r.fontFamily.trim() !== '' ? r.fontFamily : DEFAULT_FONT_FAMILY);

/** `null` for elements without text runs (picture, table, chart) and for `null` itself. */
export function readTextStyle(el: SlideElement | null | undefined): TextStyleState | null {
  if (!isTextStyled(el)) return null;
  const runs = significantRuns(el);
  const first = runs[0];
  const families = new Set(runs.map(familyOf));
  const sizes = new Set(runs.map(sizeOf));
  return {
    family: first ? familyOf(first) : DEFAULT_FONT_FAMILY,
    familyMixed: families.size > 1,
    size: first ? sizeOf(first) : DEFAULT_FONT_SIZE,
    sizeMixed: sizes.size > 1,
    bold: Boolean(first?.bold),
    italic: Boolean(first?.italic),
    underline: Boolean(first?.underline),
    strikethrough: Boolean(first?.strikethrough),
  };
}

export function clampFontSize(size: number): number {
  if (!Number.isFinite(size)) return DEFAULT_FONT_SIZE;
  return Math.min(MAX_FONT_SIZE, Math.max(MIN_FONT_SIZE, Math.round(size * 10) / 10));
}

/** Sets the family on every run; false when `el` has no text runs or nothing would change. */
export function applyFontFamily(el: SlideElement | null | undefined, family: string): boolean {
  const name = family.trim();
  if (!isTextStyled(el) || name === '') return false;
  const runs = allRuns(el);
  if (runs.length === 0 || runs.every((r) => r.fontFamily === name)) return false;
  for (const run of runs) run.fontFamily = name;
  return true;
}

/** Sets the size on every run (clamped); false when `el` has no text runs or nothing would change. */
export function applyFontSize(el: SlideElement | null | undefined, size: number): boolean {
  if (!isTextStyled(el) || !Number.isFinite(size)) return false;
  const next = clampFontSize(size);
  const runs = allRuns(el);
  if (runs.length === 0 || runs.every((r) => r.fontSize === next)) return false;
  for (const run of runs) run.fontSize = next;
  return true;
}

/** The size list with `current` merged in (kept sorted), so a size from an imported file is always selectable. */
export function sizeChoicesWith(current: number | null): number[] {
  const list = [...FONT_SIZE_CHOICES];
  if (current !== null && Number.isFinite(current) && !list.includes(current)) {
    list.push(current);
    list.sort((a, b) => a - b);
  }
  return list;
}

/** "18", "18.5", "１８", "18,5" and "18pt" read as numbers (clamped); anything else is rejected with null. */
export function parseFontSizeInput(raw: string): number | null {
  const text = raw.normalize('NFKC').trim().replace(/(pt|px)$/i, '').replace(',', '.').trim();
  if (!/^\d{1,3}(\.\d{1,2})?$/.test(text)) return null;
  const n = Number.parseFloat(text);
  return Number.isFinite(n) && n > 0 ? clampFontSize(n) : null;
}

/** 18 -> "18", 18.5 -> "18.5" (what the size field shows). */
export function formatFontSize(size: number): string {
  return String(Math.round(size * 10) / 10);
}
