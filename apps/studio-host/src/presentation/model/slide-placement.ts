/**
 * Where does a NEW table / chart / picture go on a slide that already has content? (pure)
 *
 *   pickFreeBox(slide, size, { w, h, preferred? }, options?)  ->  { x, y, w, h, strategy, overlap }
 *
 * Rules, in order:
 *  1. the preferred box (default: centred in the content area below the title) when nothing is in it;
 *  2. a free rectangle of the wanted size: candidates snap to the content-area edges, the centre and to the edges of
 *     the elements already there, the one closest to the top centre wins;
 *  3. the same with the box scaled down (90 % ... `minScale` per side, the larger boxes first; width and height may
 *     shrink independently so a chart can fill a short free band);
 *  4. nothing is free: the position (and size, 100 % ... `minScale`) that covers the least of what is there ('overlap');
 *  5. the preferred box again ('centered'), because covering something is better than leaving the slide.
 *
 * What counts as "something is there" (`occupiedRects`):
 *  - tables, charts, pictures and filled / outlined boxes: the whole box;
 *  - a text box or shape with text and no visible box: only the area the text really uses (estimated: a body
 *    placeholder with three bullets does not block the empty lower part of its box);
 *  - nothing for empty unstyled text boxes, and nothing for thin decoration bars (accent lines under the title);
 *  - rotated elements: their bounding box.
 * The title band is respected: the content area starts below the title text when the slide has a title in its upper part.
 */
import { estimateLineCount } from './deck-draft-build';
import type { PresentationDeck, Slide, SlideElement, TextParagraph } from './slide-model';
import { findTitleElement, isTextBearing, type TextBearingElement } from './slide-text';

export interface Rect {
  x: number;
  y: number;
  w: number;
  h: number;
}

export type PlacementStrategy = 'free' | 'shrunk' | 'overlap' | 'centered';

export interface FreeBox extends Rect {
  strategy: PlacementStrategy;
  /** area (pt^2) of the chosen box that covers other elements; 0 for 'free' and 'shrunk' */
  overlap: number;
}

export interface PlacementWish {
  w: number;
  h: number;
  /** where the box would go on an empty slide (default: centred below the title) */
  preferred?: Rect;
}

export interface PlacementOptions {
  /** gap kept to the slide edge (default 5 % of the width) */
  margin?: number;
  /** gap kept to other elements (default 12) */
  gap?: number;
  /** smallest share of the wanted size the box may shrink to (default 0.6) */
  minScale?: number;
  /** never shrink below these (default 160 x 100) */
  minW?: number;
  minH?: number;
}

type SlideSize = Pick<PresentationDeck, 'slideWidthPt' | 'slideHeightPt'>;
type SlideLike = Pick<Slide, 'elements'>;

const TEXT_PAD = 8;
const BULLET_INDENT = 22;
const LEVEL_INDENT = 24;
const DECOR_MAX_SIDE = 14;
/** a box that overlaps less than this (pt^2) counts as not overlapping (rounding of estimated text extents) */
const OVERLAP_EPSILON = 12;
const MAX_ELEMENTS = 80;
const SCALE_STEPS = [1, 0.9, 0.8, 0.7, 0.6];
/** candidate coordinates per axis (keeps the search bounded on slides with many elements) */
const MAX_CANDIDATES = 64;
const TITLE_ZONE = 0.4;
/** share of the wanted box's area a fully shrunk fallback "costs" (see the last tier of `pickFreeBox`) */
const SHRINK_PENALTY = 0.25;
/** the least-covering fallback must cover this much LESS (share of the box) than the default position to replace it */
const MIN_COVER_GAIN = 0.25;

const finite = (n: unknown): n is number => typeof n === 'number' && Number.isFinite(n);

/** A usable slide size: NaN / zero / negative dimensions fall back to the 16:9 default. */
function safeSize(size: SlideSize): SlideSize {
  return {
    slideWidthPt: finite(size.slideWidthPt) && size.slideWidthPt > 0 ? size.slideWidthPt : 960,
    slideHeightPt: finite(size.slideHeightPt) && size.slideHeightPt > 0 ? size.slideHeightPt : 540,
  };
}

function paragraphHeight(p: TextParagraph, widthPt: number): number {
  const size = Math.max(6, ...p.runs.map((r) => (finite(r.fontSize) && r.fontSize > 0 ? r.fontSize : 18)));
  const indent = (p.bullet && p.bullet !== 'none' ? BULLET_INDENT : 0) + Math.max(0, Math.trunc(p.level ?? 0)) * LEVEL_INDENT;
  const text = p.runs.map((r) => r.text).join('');
  const lines = text === '' ? 1 : estimateLineCount(text, size, widthPt - indent);
  return lines * size * (finite(p.lineHeight) && p.lineHeight > 0 ? p.lineHeight : 1.25);
}

/** Estimated height (pt) the text of a text box / shape uses, padding included. */
export function estimateTextExtentHeight(el: TextBearingElement): number {
  const inner = Math.max(24, el.w - TEXT_PAD * 2);
  return el.paragraphs.reduce((sum, p) => sum + paragraphHeight(p, inner), TEXT_PAD * 2);
}

function hasVisibleText(el: TextBearingElement): boolean {
  return el.paragraphs.some((p) => p.runs.some((r) => r.text.trim() !== ''));
}

const visibleColor = (c: string | undefined): boolean => Boolean(c) && c !== 'none' && c !== 'transparent';

function hasVisibleBox(el: TextBearingElement): boolean {
  if (el.kind === 'shape') return true;
  return visibleColor(el.fill) || (visibleColor(el.stroke) && (el.strokeWidth ?? 0) > 0);
}

/** Bounding box of the (possibly rotated) element box. */
export function rotatedBounds(el: Pick<SlideElement, 'x' | 'y' | 'w' | 'h' | 'rotation'>): Rect {
  const rot = ((finite(el.rotation) ? el.rotation : 0) % 360 + 360) % 360;
  if (rot === 0) return { x: el.x, y: el.y, w: el.w, h: el.h };
  const rad = (rot * Math.PI) / 180;
  const cos = Math.abs(Math.cos(rad));
  const sin = Math.abs(Math.sin(rad));
  const w = el.w * cos + el.h * sin;
  const h = el.w * sin + el.h * cos;
  const cx = el.x + el.w / 2;
  const cy = el.y + el.h / 2;
  return { x: cx - w / 2, y: cy - h / 2, w, h };
}

/** The part of a text box the text really covers (vertical alignment honoured). */
function textExtent(el: TextBearingElement): Rect {
  const used = Math.min(el.h, estimateTextExtentHeight(el));
  const y = el.verticalAlign === 'middle' ? el.y + (el.h - used) / 2 : el.verticalAlign === 'bottom' ? el.y + el.h - used : el.y;
  return { x: el.x, y, w: el.w, h: used };
}

/** A shape without paragraphs is not text-bearing, so it reaches the check after the text branch of `occupiedRect`. */
function isThinDecorShape(el: SlideElement): boolean {
  return el.kind === 'shape' && Math.min(el.w, el.h) <= DECOR_MAX_SIDE;
}

function occupiedRect(el: SlideElement): Rect | null {
  if (![el.x, el.y, el.w, el.h].every(finite) || el.w <= 0 || el.h <= 0) return null;
  if (isTextBearing(el)) {
    const text = hasVisibleText(el);
    const isLine = el.kind === 'shape' && (el.preset === 'line' || el.preset === 'arrowLine');
    if (!text && !isLine && Math.min(el.w, el.h) <= DECOR_MAX_SIDE) return null;
    if (!text && el.kind === 'text' && !hasVisibleBox(el)) return null;
    if (!text || hasVisibleBox(el)) return rotatedBounds(el);
    return rotatedBounds({ ...el, ...textExtent(el) });
  }
  if (isThinDecorShape(el)) return null;
  return rotatedBounds(el);
}

/** Rectangles of a slide that new content must not cover (see the header for what counts). */
export function occupiedRects(slide: SlideLike): Rect[] {
  const rects: Rect[] = [];
  for (const el of slide.elements.slice(0, MAX_ELEMENTS)) {
    const rect = occupiedRect(el);
    if (rect) rects.push(rect);
  }
  return rects;
}

/** Bottom edge (pt) of the slide title when it sits in the upper part of the slide, else null. */
export function titleBottom(slide: SlideLike, size: SlideSize): number | null {
  const title = findTitleElement(slide as Slide);
  if (!title || !hasVisibleText(title)) return null;
  const rect = rotatedBounds({ ...title, ...textExtent(title) });
  return rect.y + rect.h / 2 < size.slideHeightPt * TITLE_ZONE ? rect.y + rect.h : null;
}

/** The area new content may use: inside the margins and below the title text. */
export function contentArea(slide: SlideLike, size: SlideSize, options: PlacementOptions = {}): Rect {
  const margin = finite(options.margin) ? Math.max(0, options.margin) : Math.round(size.slideWidthPt * 0.05);
  const gap = finite(options.gap) ? Math.max(0, options.gap) : 12;
  const bottom = titleBottom(slide, size);
  const top = bottom === null ? margin : Math.min(size.slideHeightPt / 2, bottom + gap);
  return {
    x: margin,
    y: top,
    w: Math.max(40, size.slideWidthPt - margin * 2),
    h: Math.max(40, size.slideHeightPt - margin - top),
  };
}

export function overlapArea(a: Rect, b: Rect): number {
  const w = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x);
  const h = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y);
  return w > 0 && h > 0 ? w * h : 0;
}

function totalOverlap(box: Rect, rects: readonly Rect[]): number {
  let sum = 0;
  for (const rect of rects) sum += overlapArea(box, rect);
  return sum;
}

function centeredIn(area: Rect, w: number, h: number): Rect {
  return { x: Math.round(area.x + (area.w - w) / 2), y: Math.round(area.y + (area.h - h) / 2), w, h };
}

/** Default wish position: horizontally centred, at the top of the content area. */
export function defaultPreferred(area: Rect, w: number, h: number): Rect {
  return { x: Math.round(area.x + (area.w - w) / 2), y: Math.round(area.y), w, h };
}

function candidateValues(base: number[], extra: number[], lo: number, hi: number): number[] {
  const seen = new Set<number>();
  for (const v of [...base, ...extra]) {
    if (!finite(v)) continue;
    const clamped = Math.round(Math.min(Math.max(v, lo), hi));
    seen.add(clamped);
  }
  return [...seen].slice(0, MAX_CANDIDATES);
}

/** (width scale, height scale) pairs, the largest area first; uniform scales win ties, extreme squeezing is skipped. */
function scaleCombos(minScale: number): Array<[number, number]> {
  const steps = SCALE_STEPS.filter((s) => s >= minScale - 1e-9);
  const combos: Array<[number, number]> = [];
  for (const sx of steps) for (const sy of steps) combos.push([sx, sy]);
  return combos.sort((a, b) => b[0] * b[1] - a[0] * a[1] || Math.abs(a[0] - a[1]) - Math.abs(b[0] - b[1]));
}

/** Candidate positions of a w x h box in the area (null when the box does not fit it) and their closeness-to-top-centre cost. */
function candidateGrid(area: Rect, rects: readonly Rect[], w: number, h: number, gap: number) {
  const loX = area.x;
  const hiX = area.x + area.w - w;
  const loY = area.y;
  const hiY = area.y + area.h - h;
  if (hiX < loX - 0.5 || hiY < loY - 0.5) return null;
  const xs = candidateValues(
    [loX, (loX + hiX) / 2, hiX],
    rects.flatMap((r) => [r.x + r.w + gap, r.x - gap - w, r.x]),
    loX,
    Math.max(loX, hiX),
  );
  const ys = candidateValues(
    [loY, (loY + hiY) / 2, hiY],
    rects.flatMap((r) => [r.y + r.h + gap, r.y - gap - h, r.y]),
    loY,
    Math.max(loY, hiY),
  );
  const idealX = (loX + hiX) / 2;
  return { xs, ys, cost: (x: number, y: number) => (y - loY) + Math.abs(x - idealX) * 0.6 };
}

function bestFreeCandidate(area: Rect, rects: readonly Rect[], w: number, h: number, gap: number): Rect | null {
  const grid = candidateGrid(area, rects, w, h, gap);
  if (!grid) return null;
  let best: Rect | null = null;
  let bestCost = Infinity;
  for (const x of grid.xs) {
    for (const y of grid.ys) {
      // keep the gap to other elements too: a box that merely touches them looks like a mistake
      const grown = { x: x - gap / 2, y: y - gap / 2, w: w + gap, h: h + gap };
      if (totalOverlap(grown, rects) > OVERLAP_EPSILON) continue;
      const cost = grid.cost(x, y);
      if (cost < bestCost) {
        bestCost = cost;
        best = { x, y, w, h };
      }
    }
  }
  return best;
}

/** The position of a w x h box that covers the least (area of other content); ties go to the top centre. */
function leastCoveringCandidate(area: Rect, rects: readonly Rect[], w: number, h: number, gap: number): { box: Rect; covered: number } | null {
  const grid = candidateGrid(area, rects, w, h, gap);
  if (!grid) return null;
  let best: { box: Rect; covered: number } | null = null;
  let bestCost = Infinity;
  for (const x of grid.xs) {
    for (const y of grid.ys) {
      const covered = totalOverlap({ x, y, w, h }, rects);
      const cost = covered + grid.cost(x, y) * 0.01;
      if (cost < bestCost) {
        bestCost = cost;
        best = { box: { x, y, w, h }, covered };
      }
    }
  }
  return best;
}

/** See the header. Never throws; NaN / negative inputs fall back to the centred box. */
export function pickFreeBox(slide: SlideLike, rawSize: SlideSize, wish: PlacementWish, options: PlacementOptions = {}): FreeBox {
  const size = safeSize(rawSize);
  const area = contentArea(slide, size, options);
  const w = finite(wish.w) && wish.w > 0 ? Math.min(wish.w, size.slideWidthPt) : area.w / 2;
  const h = finite(wish.h) && wish.h > 0 ? Math.min(wish.h, size.slideHeightPt) : area.h / 2;
  const preferred = wish.preferred && [wish.preferred.x, wish.preferred.y, wish.preferred.w, wish.preferred.h].every(finite)
    ? wish.preferred
    : defaultPreferred(area, Math.min(w, area.w), Math.min(h, area.h));
  const rects = occupiedRects(slide);
  const keep = (box: Rect, strategy: PlacementStrategy): FreeBox => ({ ...box, strategy, overlap: totalOverlap(box, rects) });

  if (totalOverlap(preferred, rects) <= OVERLAP_EPSILON) return keep(preferred, 'free');

  const gap = finite(options.gap) ? Math.max(0, options.gap) : 12;
  const minScale = finite(options.minScale) ? Math.min(1, Math.max(0.1, options.minScale)) : 0.6;
  const minW = Math.min(options.minW ?? 160, w);
  const minH = Math.min(options.minH ?? 100, h);
  for (const [sx, sy] of scaleCombos(minScale)) {
    const sw = Math.round(w * sx);
    const sh = Math.round(h * sy);
    if (sw < minW || sh < minH) continue;
    const found = bestFreeCandidate(area, rects, sw, sh, gap);
    if (found) return keep(found, sx === 1 && sy === 1 ? 'free' : 'shrunk');
  }
  // Nothing is free: cover as little as possible. Shrinking costs a share of the wanted area so a tiny box that covers a
  // little less does not beat the full-size one that covers a little more.
  let least: { box: Rect; cost: number } | null = null;
  for (const [sx, sy] of scaleCombos(minScale)) {
    const sw = Math.round(w * sx);
    const sh = Math.round(h * sy);
    if (sw < minW || sh < minH) continue;
    const found = leastCoveringCandidate(area, rects, sw, sh, gap);
    if (!found) continue;
    const cost = found.covered + (1 - sx * sy) * w * h * SHRINK_PENALTY;
    if (!least || cost < least.cost - OVERLAP_EPSILON) least = { box: found.box, cost };
  }
  // ... but only when that is clearly better (a quarter less of the box covered); on a slide that is covered all over,
  // the predictable default position wins.
  const covered = (box: Rect) => totalOverlap(box, rects) / Math.max(1, box.w * box.h);
  if (least && covered(least.box) <= covered(preferred) - MIN_COVER_GAIN) return keep(least.box, 'overlap');
  const fallback = centeredIn(area, Math.min(w, area.w), Math.min(h, area.h));
  return keep(wish.preferred ? preferred : fallback, 'centered');
}
