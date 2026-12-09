/**
 * Outline source -> ordered `OutlineSourceItem`s for the deck builder (pure).
 *
 * Decides what counts as a heading (automatic headings can be switched off), falls back to paragraph
 * groups when the document has no headings at all, and reports the structure it found so the dialog can
 * explain what is going to happen.
 */
import type { OutlineSourceItem } from '../../presentation/pure';
import { collapseWhitespace, splitSentences } from '../../presentation/model/slide-text';
import type { DocOutlineEntry } from '../bridges/doc-outline-source';

/** What the document looks like to the converter. */
export type DocStructure =
  /** the document has headings */
  | 'headings'
  /** no headings: body paragraphs are grouped, groups are titled "Part n" */
  | 'paragraphs'
  /** nothing that can become a slide */
  | 'empty';

export interface DocHeadingCounts {
  h1: number;
  h2: number;
  h3: number;
  paragraphs: number;
}

export interface PreparedItems {
  items: OutlineSourceItem[];
  counts: DocHeadingCounts;
  structure: DocStructure;
  /** Text of the only level-1 heading, or null when there are none / several. */
  soleLevel1: string | null;
  /** No level-2 headings exist, so level-3 headings were promoted to content slides. */
  level3Promoted: boolean;
}

export interface PrepareOptions {
  includeAutoHeadings: boolean;
  maxBullets: number;
  /** Title of paragraph group n (1-based) when the document has no headings. */
  chunkTitle: (n: number) => string;
}

function demote(entry: DocOutlineEntry, includeAuto: boolean): DocOutlineEntry {
  if (entry.kind === 'heading' && entry.auto && !includeAuto) {
    return { kind: 'paragraph', text: entry.text, listed: false, level: 0 };
  }
  return entry;
}

/** Bullets one paragraph is expected to produce (sentences; a list item stays one bullet). */
function estimateBullets(item: Extract<OutlineSourceItem, { kind: 'paragraph' }>): number {
  if (item.listed) return 1;
  return Math.max(1, splitSentences(collapseWhitespace(item.text)).length);
}

/** Inserts a synthetic level-2 heading before each group of paragraphs that fills one slide. */
export function groupParagraphs(
  paragraphs: readonly Extract<OutlineSourceItem, { kind: 'paragraph' }>[],
  maxBullets: number,
  chunkTitle: (n: number) => string,
): OutlineSourceItem[] {
  const out: OutlineSourceItem[] = [];
  let used = 0;
  let group = 0;
  for (const paragraph of paragraphs) {
    const cost = estimateBullets(paragraph);
    if (group === 0 || (used > 0 && used + cost > maxBullets)) {
      group += 1;
      used = 0;
      out.push({ kind: 'heading', level: 2, text: chunkTitle(group) });
    }
    out.push(paragraph);
    used += cost;
  }
  return out;
}

export function prepareItems(entries: readonly DocOutlineEntry[], options: PrepareOptions): PreparedItems {
  const items: OutlineSourceItem[] = [];
  const counts: DocHeadingCounts = { h1: 0, h2: 0, h3: 0, paragraphs: 0 };
  const level1: string[] = [];
  for (const raw of entries) {
    const entry = demote(raw, options.includeAutoHeadings);
    const text = collapseWhitespace(entry.text);
    if (text === '') continue;
    if (entry.kind === 'heading') {
      const level = entry.level >= 3 ? 3 : entry.level <= 1 ? 1 : 2;
      counts[level === 1 ? 'h1' : level === 2 ? 'h2' : 'h3'] += 1;
      if (level === 1) level1.push(text);
      items.push({ kind: 'heading', level, text });
    } else {
      counts.paragraphs += 1;
      items.push({ kind: 'paragraph', text, listed: entry.listed, level: entry.level });
    }
  }
  const headings = counts.h1 + counts.h2 + counts.h3;
  const soleLevel1 = level1.length === 1 ? level1[0] : null;
  const base = { counts, soleLevel1, level3Promoted: false };
  if (headings === 0 && counts.paragraphs === 0) return { ...base, items: [], structure: 'empty' };
  if (headings === 0) {
    const paragraphs = items.filter((item): item is Extract<OutlineSourceItem, { kind: 'paragraph' }> => item.kind === 'paragraph');
    return { ...base, items: groupParagraphs(paragraphs, options.maxBullets, options.chunkTitle), structure: 'paragraphs' };
  }
  // Without level-2 headings a level-3 heading would only ever become a bullet of the previous slide.
  const promote = counts.h2 === 0 && counts.h3 > 0;
  const promoted = promote
    ? items.map((item): OutlineSourceItem => (item.kind === 'heading' && item.level === 3 ? { ...item, level: 2 } : item))
    : items;
  return { ...base, items: promoted, structure: 'headings', level3Promoted: promote };
}
