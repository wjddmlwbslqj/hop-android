/**
 * Paragraph-level helpers for the slide outline (pure, structural sharing: untouched paragraphs,
 * elements and slides keep their object identity).
 */
import type { Slide, TextElement, TextParagraph } from './slide-model';
import { cleanText, collapseWhitespace, describeSlideTitle, findTitleElement, paragraphText } from './slide-text';

export const MAX_PARAGRAPH_LEVEL = 8;

/** Outline row as the rebuild step sees it (see slide-outline-model.ts for the full type). */
export interface RebuildRow {
  level: number;
  text: string;
  /** 'text' rows have no bullet; every other (or missing) kind is a bullet when it is a new paragraph. */
  kind?: string;
  elementId?: string;
  paragraphIndex?: number;
}

export function isBlankParagraph(p: TextParagraph): boolean {
  return cleanText(paragraphText(p)).trim() === '';
}

export function paragraphLevelOf(row: Pick<RebuildRow, 'level'>): number {
  return Math.max(0, Math.min(MAX_PARAGRAPH_LEVEL, Math.trunc(row.level) - 1));
}

function withLevel(p: TextParagraph, level: number): TextParagraph {
  const { level: _old, ...rest } = p; // eslint-disable-line @typescript-eslint/no-unused-vars
  return level > 0 ? { ...rest, level } : rest;
}

function withText(p: TextParagraph, text: string): TextParagraph {
  const run = p.runs.find((r) => r.text.trim() !== '') ?? p.runs[0] ?? { text: '' };
  return { ...p, runs: [{ ...run, text }] };
}

const FALLBACK_PARAGRAPH: TextParagraph = { align: 'left', bullet: 'bullet', lineHeight: 1.25, runs: [{ text: '' }] };

/** Where the visible title text lives. `pinned`: the paragraph is also body text of its element. */
export interface TitleHost { element: TextElement; paragraphIndex: number; pinned: boolean }

export function titleHostOf(slide: Slide): TitleHost | null {
  const info = describeSlideTitle(slide);
  const byInfo = info.elementId ? slide.elements.find((e) => e.id === info.elementId) : undefined;
  const candidate = byInfo ?? findTitleElement(slide, { allowEmpty: true }) ?? undefined;
  const element = slide.elements.find((e): e is TextElement => e.kind === 'text' && e.id === candidate?.id);
  if (!element) return null;
  const idx = element.paragraphs.findIndex((p) => !isBlankParagraph(p));
  return { element, paragraphIndex: Math.max(0, idx), pinned: info.source === 'text' };
}

function replaceFirstLine(p: TextParagraph, text: string): TextParagraph {
  const lines = cleanText(paragraphText(p)).split(/\r?\n|\r/);
  const at = lines.findIndex((l) => l.trim() !== '');
  if (at < 0) return withText(p, text);
  lines[at] = text;
  return withText(p, lines.join('\n'));
}

/** Writes `text` as the headline; the slide label follows only when it mirrored the old headline. */
export function rewriteTitle(slide: Slide, text: string): Slide {
  const old = describeSlideTitle(slide).text;
  if (old === text) return slide;
  const host = titleHostOf(slide);
  let elements = slide.elements;
  if (host) {
    const paragraphs = host.element.paragraphs.length > 0 ? [...host.element.paragraphs] : [FALLBACK_PARAGRAPH];
    paragraphs[host.paragraphIndex] = replaceFirstLine(paragraphs[host.paragraphIndex] ?? FALLBACK_PARAGRAPH, text);
    elements = slide.elements.map((e) => (e.id === host.element.id ? { ...host.element, paragraphs } : e));
  }
  const mirrors = collapseWhitespace(slide.title ?? '') === old || !host;
  return { ...slide, elements, title: mirrors ? text : slide.title };
}

function reuse(p: TextParagraph, row: RebuildRow): TextParagraph {
  const level = paragraphLevelOf(row);
  const sameText = collapseWhitespace(paragraphText(p)) === row.text;
  if (sameText && (p.level ?? 0) === level) return p;
  return withLevel(sameText ? p : withText(p, row.text), level);
}

function fresh(template: TextParagraph | undefined, row: RebuildRow): TextParagraph {
  const base = template ?? FALLBACK_PARAGRAPH;
  const bullet = row.kind === 'text' ? 'none' : (base.bullet && base.bullet !== 'none' ? base.bullet : 'bullet');
  return withLevel(withText({ ...base, bullet }, row.text), paragraphLevelOf(row));
}

/**
 * Rebuilds `el.paragraphs` from outline rows, in row order. Rows whose `elementId`/`paragraphIndex`
 * point at a paragraph of this element keep that paragraph's formatting (text and level are updated only when they differ);
 * other rows are new paragraphs cloned from the previous one. Blank paragraphs and `pinned` indices
 * (text the outline does not show) are preserved at their original relative position. Returns `el`
 * itself when nothing changed.
 */
export function rebuildTextElement(el: TextElement, rows: readonly RebuildRow[], pinned: ReadonlySet<number> = new Set()): TextElement {
  const orig = el.paragraphs;
  const keep = orig.map((_p, i) => i).filter((i) => pinned.has(i) || isBlankParagraph(orig[i]));
  const keepSet = new Set(keep);
  const used = new Set<number>();
  const out: TextParagraph[] = [];
  let next = 0;
  const flushBefore = (limit: number): void => {
    while (next < keep.length && keep[next] < limit) out.push(orig[keep[next++]]);
  };
  const fallback = orig.find((_p, i) => !keepSet.has(i));
  let previous: TextParagraph | undefined;
  for (const row of rows) {
    const k = row.elementId === el.id && row.paragraphIndex !== undefined ? row.paragraphIndex : -1;
    if (k >= 0 && k < orig.length && !used.has(k) && !keepSet.has(k)) {
      used.add(k);
      flushBefore(k);
      previous = reuse(orig[k], row);
    } else {
      previous = fresh(previous ?? fallback ?? orig[0], row);
    }
    out.push(previous);
  }
  flushBefore(Number.POSITIVE_INFINITY);
  if (out.length === 0) out.push(withText(orig[0] ?? FALLBACK_PARAGRAPH, ''));
  const same = out.length === orig.length && out.every((p, i) => p === orig[i]);
  return same ? el : { ...el, paragraphs: out };
}
