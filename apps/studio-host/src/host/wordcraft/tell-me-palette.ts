/**
 * The list the Tell Me palette shows for a query: which sections, which rows, which row is selectable.
 * Pure (no DOM), so the keyboard and ranking behaviour is covered by Vitest; `tell-me.ts` only paints it.
 */
import type { AppMode } from '../bridges/app-mode';
import { isWorkspaceMode, TELL_ME_SUGGESTED_IDS_BY_MODE, type PaletteEntry } from './tell-me-modes';
import { rankTellMeMatches } from './tell-me-model';

export type PaletteSectionKind = 'recent' | 'suggested' | 'results' | 'unavailable';

export interface PaletteSection {
  kind: PaletteSectionKind;
  entries: PaletteEntry[];
}

export const MAX_RESULTS = 24;
export const MAX_UNAVAILABLE = 6;
export const MAX_QUERY_LENGTH = 120;

// C0/C1 controls, soft hyphen, zero-width characters and bidi overrides: invisible, so they would only make a query
// "match nothing" for no visible reason (written as escapes on purpose: the source must show what it strips)
// eslint-disable-next-line no-control-regex
const INVISIBLE = /[\u0000-\u001f\u007f-\u009f\u00ad\u200b-\u200f\u202a-\u202e\u2060-\u2064\u2066-\u2069\ufeff]/g;

/**
 * NFKC (composes Hangul, folds full-width Latin an IME in full-width mode produces), no invisible characters, bounded:
 * a pasted megabyte must not stall the ranking.
 */
export function normalizeQuery(raw: string): string {
  return raw.normalize('NFKC').replace(INVISIBLE, '').trim().slice(0, MAX_QUERY_LENGTH).trim();
}

function byId(entries: readonly PaletteEntry[]): Map<string, PaletteEntry> {
  return new Map(entries.map((entry) => [entry.id, entry]));
}

function searchSections(mode: AppMode, query: string, entries: readonly PaletteEntry[]): PaletteSection[] {
  // Array.prototype.sort is stable: workspace ties keep the curated table order (Sort A-Z before Z-A in every language).
  const ranked = rankTellMeMatches(query, entries, isWorkspaceMode(mode) ? 'order' : 'label') as PaletteEntry[];
  const enabled = ranked.filter((entry) => entry.enabled).slice(0, MAX_RESULTS);
  const sections: PaletteSection[] = [{ kind: 'results', entries: enabled }];
  // The document list has never shown disabled commands; a workspace list explains them instead of hiding them.
  if (isWorkspaceMode(mode)) {
    sections.push({ kind: 'unavailable', entries: ranked.filter((entry) => !entry.enabled).slice(0, MAX_UNAVAILABLE) });
  }
  return sections;
}

function idleSections(mode: AppMode, entries: readonly PaletteEntry[], recentIds: readonly string[]): PaletteSection[] {
  const lookup = byId(entries);
  const usable = (id: string): PaletteEntry | null => {
    const entry = lookup.get(id);
    return entry?.enabled ? entry : null;
  };
  const recent = recentIds.map(usable).filter((entry): entry is PaletteEntry => entry !== null);
  const seen = new Set(recent.map((entry) => entry.id));
  const suggested = TELL_ME_SUGGESTED_IDS_BY_MODE[mode]
    .filter((id) => !seen.has(id))
    .map(usable)
    .filter((entry): entry is PaletteEntry => entry !== null);
  return [
    { kind: 'recent', entries: recent },
    { kind: 'suggested', entries: suggested },
  ];
}

export interface PaletteInput {
  mode: AppMode;
  query: string;
  entries: readonly PaletteEntry[];
  recentIds: readonly string[];
}

/** Sections in display order, empty ones dropped. Recent and suggested rows are always enabled ones. */
export function buildPaletteSections(input: PaletteInput): PaletteSection[] {
  const query = normalizeQuery(input.query);
  const sections = query
    ? searchSections(input.mode, query, input.entries)
    : idleSections(input.mode, input.entries, input.recentIds);
  return sections.filter((section) => section.entries.length > 0);
}

export function flattenSections(sections: readonly PaletteSection[]): PaletteEntry[] {
  return sections.flatMap((section) => section.entries);
}

/** First row that can run, or -1. */
export function firstSelectable(rows: readonly PaletteEntry[]): number {
  return rows.findIndex((row) => row.enabled);
}

/**
 * Arrow-key move over the flat row list: wraps around and skips rows that cannot run.
 * `current` may be -1 (nothing selected). Returns -1 when no row can run.
 */
export function moveSelection(rows: readonly PaletteEntry[], current: number, delta: 1 | -1): number {
  const count = rows.length;
  if (count === 0) return -1;
  // Nothing selected yet: Down starts at the first row, Up at the last.
  let index = current < 0 || current >= count ? (delta > 0 ? -1 : 0) : current;
  for (let step = 0; step < count; step += 1) {
    index = (((index + delta) % count) + count) % count;
    if (rows[index].enabled) return index;
  }
  return -1;
}
