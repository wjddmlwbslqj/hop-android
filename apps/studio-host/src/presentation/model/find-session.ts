/**
 * State machine helpers of the slide find / replace bar (pure; no DOM, no i18n literals). The bar keeps the settings,
 * the last search result and the ACTIVE POSITION (where the user is); everything here is a function of those.
 *
 * Positions are positional ({slideIndex, fieldIndex, start}), never object references, so they stay meaningful after a
 * replace / undo re-ran the search on a replaced deck object.
 */
import { findInDeck, HARD_MAX_MATCHES, nextMatchIndex, planReplace, planReplaceAll } from './slide-find';
import type { FindOptions, FindResult, FindScope, MatchPosition, ReplacePlan, SlideFindMatch } from './slide-find';
import type { PresentationDeck, SlideElement } from './slide-model';

export interface SlideFindSettings {
  matchCase: boolean;
  wholeWord: boolean;
  scope: FindScope;
  includeNotes: boolean;
}

export const DEFAULT_SLIDE_FIND_SETTINGS: Readonly<SlideFindSettings> = {
  matchCase: false,
  wholeWord: false,
  scope: 'all',
  includeNotes: true,
};

/** What the search needs to know about the host right now. `selectionIds` is frozen by the bar for scope 'selection'. */
export interface FindContext {
  activeSlideIndex: number;
  selectionIds: readonly string[];
}

export const FIND_CAP_FOR_DISPLAY = 5000;
/** The deck search builds one regular expression from the query; very long queries make the engine throw (stack overflow). */
export const MAX_FIND_QUERY_CHARS = 1000;

export const clampFindQuery = (query: string): string => (query.length > MAX_FIND_QUERY_CHARS ? query.slice(0, MAX_FIND_QUERY_CHARS) : query);

export function toFindOptions(settings: SlideFindSettings, ctx: FindContext, maxMatches?: number): FindOptions {
  return {
    matchCase: settings.matchCase,
    wholeWord: settings.wholeWord,
    scope: settings.scope,
    slideIndex: ctx.activeSlideIndex,
    selectedElementIds: settings.scope === 'selection' ? ctx.selectionIds : undefined,
    // notes belong to a slide, not to an element: a selection search never reads them
    includeNotes: settings.includeNotes && settings.scope !== 'selection',
    ...(maxMatches !== undefined ? { maxMatches } : {}),
  };
}

export function searchDeck(deck: PresentationDeck, query: string, settings: SlideFindSettings, ctx: FindContext): FindResult {
  try {
    return findInDeck(deck, clampFindQuery(query), toFindOptions(settings, ctx, FIND_CAP_FOR_DISPLAY));
  } catch {
    return { matches: [], truncated: false };
  }
}

export const matchPosition = (m: SlideFindMatch): MatchPosition => ({ slideIndex: m.slideIndex, fieldIndex: m.fieldIndex, start: m.start });

export const samePosition = (a: MatchPosition, b: MatchPosition): boolean =>
  a.slideIndex === b.slideIndex && a.fieldIndex === b.fieldIndex && a.start === b.start;

/** A position that sorts before every match of `slideIndex`: "I am on this slide, nothing visited yet". */
export const positionBeforeSlide = (slideIndex: number): MatchPosition => ({ slideIndex, fieldIndex: -1, start: -1 });

/**
 * Position right after a replacement of `m` by `replacementLength` characters: the next search continues behind the
 * inserted text, so a replacement that contains the query is never replaced again.
 */
export const positionAfterReplace = (m: SlideFindMatch, replacementLength: number): MatchPosition => ({
  slideIndex: m.slideIndex,
  fieldIndex: m.fieldIndex,
  start: m.start + Math.max(replacementLength, 1) - 1,
});

/**
 * Where the search continues from. The remembered position is only trusted while the user is still on its slide;
 * after navigating elsewhere (filmstrip, arrow keys) the search restarts at the beginning of the slide on screen.
 */
export function effectiveActive(active: MatchPosition | null, activeSlideIndex: number): MatchPosition {
  return active && active.slideIndex === activeSlideIndex ? active : positionBeforeSlide(activeSlideIndex);
}

/** Next / previous match from `active` with wrap-around; `inclusive` accepts a match located exactly at `active`. */
export function pickMatch(
  matches: readonly SlideFindMatch[],
  active: MatchPosition | null,
  dir: 1 | -1,
  inclusive: boolean,
): SlideFindMatch | null {
  const i = nextMatchIndex(matches, active, dir, inclusive);
  return i < 0 ? null : matches[i];
}

export interface FindCounter {
  /** 1-based index of the active match, 0 when the active position is not on a match */
  current: number;
  total: number;
  /** the search stopped at its cap: there are more matches than `total` */
  more: boolean;
}

export function counterFor(result: FindResult, active: MatchPosition | null): FindCounter {
  const total = result.matches.length;
  const at = active ? result.matches.findIndex((m) => samePosition(matchPosition(m), active)) : -1;
  return { current: at + 1, total, more: result.truncated };
}

/** Replace plan for exactly the match at `active`; null when `active` is not on a match (the caller just moves on). */
export function planReplaceCurrent(
  deck: PresentationDeck,
  matches: readonly SlideFindMatch[],
  active: MatchPosition | null,
  replacement: string,
): { plan: ReplacePlan; match: SlideFindMatch } | null {
  const match = active ? matches.find((m) => samePosition(matchPosition(m), active)) : undefined;
  if (!match) return null;
  return { plan: planReplace(deck, [match], replacement), match };
}

/** Replace plan for every occurrence in scope (up to the hard safety cap). */
export function planReplaceEverything(
  deck: PresentationDeck,
  query: string,
  settings: SlideFindSettings,
  ctx: FindContext,
  replacement: string,
): ReplacePlan {
  try {
    return planReplaceAll(deck, clampFindQuery(query), toFindOptions(settings, ctx, HARD_MAX_MATCHES), replacement);
  } catch {
    return { deck, count: 0, skipped: 0, changedSlideIds: [], truncated: false };
  }
}

export interface WhereLabels {
  slide: (n: number) => string;
  cell: (row: number, col: number) => string;
  notes: string;
  slideTitle: string;
  textBox: string;
  shape: string;
  table: string;
  chartTitle: string;
  chartCategory: string;
  chartSeries: string;
}

function elementKindOf(deck: PresentationDeck, m: SlideFindMatch): SlideElement['kind'] | null {
  return deck.slides[m.slideIndex]?.elements.find((el) => el.id === m.elementId)?.kind ?? null;
}

/** Short, human readable location of a match: "Slide 3 · Table R2C3" (labels come from the caller's i18n). */
export function describeMatchWhere(deck: PresentationDeck, m: SlideFindMatch, labels: WhereLabels): string {
  const parts = [labels.slide(m.slideIndex + 1)];
  const t = m.target;
  if (t.kind === 'notes') parts.push(labels.notes);
  else if (t.kind === 'slideTitle') parts.push(labels.slideTitle);
  else if (t.kind === 'cell') parts.push(`${labels.table} ${labels.cell(t.row + 1, t.col + 1)}`);
  else if (t.kind === 'chartTitle') parts.push(labels.chartTitle);
  else if (t.kind === 'chartCategory') parts.push(labels.chartCategory);
  else if (t.kind === 'chartSeries') parts.push(labels.chartSeries);
  else parts.push(elementKindOf(deck, m) === 'shape' ? labels.shape : labels.textBox);
  return parts.join(' · ');
}

/** Element to select on the canvas for a match; null for fields that are not elements (notes, slide label). */
export function elementIdToSelect(m: SlideFindMatch): string | null {
  return m.target.kind === 'notes' || m.target.kind === 'slideTitle' ? null : m.elementId;
}

/** Ids of the elements that contain at least one match on slide `slideIndex` (for the soft outline of all hits). */
export function hitElementIds(matches: readonly SlideFindMatch[], slideIndex: number): Set<string> {
  const ids = new Set<string>();
  for (const m of matches) {
    if (m.slideIndex === slideIndex && elementIdToSelect(m)) ids.add(m.elementId);
  }
  return ids;
}
