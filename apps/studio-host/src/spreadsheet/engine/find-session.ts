import type { RangeCoord } from './cell-ref';
import {
  findMatches,
  nextMatchIndex,
  replaceAll,
  replaceOne,
  type CellPosition,
  type FindMatch,
  type FindOptions,
  type FindResult,
  type ReplacePlan,
} from './find-replace';
import { cellKey, type Workbook } from './workbook-model';

/**
 * Pure state helpers behind the sheet find / replace bar: option mapping, the "n / m" counter,
 * wrap-around navigation and the replace plans. The DOM layer (`ui/sheet-find-bar.ts`) only wires
 * inputs to these functions; everything here is node-testable.
 */
export interface FindSettings {
  matchCase: boolean;
  wholeCell: boolean;
  /** Search formula text / raw constants (on) or only what the cells display (off). */
  inFormulas: boolean;
  allSheets: boolean;
  /** Restrict the search to `FindScope.selection` (single sheet only). */
  selectionOnly: boolean;
}

export const DEFAULT_FIND_SETTINGS: FindSettings = {
  matchCase: false,
  wholeCell: false,
  inFormulas: true,
  allSheets: false,
  selectionOnly: false,
};

export interface FindScope {
  sheetIndex: number;
  /** The range frozen when "selection only" was switched on. */
  selection: RangeCoord | null;
}

export function toFindOptions(settings: FindSettings, scope: FindScope): FindOptions {
  const restrict = settings.selectionOnly && !settings.allSheets && scope.selection !== null;
  return {
    matchCase: settings.matchCase,
    wholeCell: settings.wholeCell,
    inFormulas: settings.inFormulas,
    inValues: true,
    within: restrict ? 'selection' : 'sheet',
    ...(restrict && scope.selection ? { selection: scope.selection } : {}),
  };
}

function scopeTarget(settings: FindSettings, scope: FindScope): number | 'all' {
  return settings.allSheets ? 'all' : scope.sheetIndex;
}

export function searchWorkbook(workbook: Workbook, query: string, settings: FindSettings, scope: FindScope): FindResult {
  return findMatches(workbook, scopeTarget(settings, scope), query, toFindOptions(settings, scope));
}

export function toPosition(sheet: number, row: number, col: number): CellPosition {
  return { sheet, row, col };
}

/** Index of the match sitting exactly at `active`, or -1. */
export function indexOfActive(matches: readonly FindMatch[], active: CellPosition): number {
  return matches.findIndex((m) => m.sheet === active.sheet && m.row === active.row && m.col === active.col);
}

/**
 * Next / previous match with wrap-around. `inclusive` accepts a match at the active cell itself
 * (what typing a new query wants); stepping with Enter is exclusive so the bar always advances.
 */
export function pickMatch(matches: readonly FindMatch[], active: CellPosition, dir: 1 | -1, inclusive: boolean): FindMatch | null {
  const index = nextMatchIndex(matches, active, dir, inclusive);
  return index < 0 ? null : matches[index];
}

export interface FindCounter {
  /** 1-based position of the active cell among the matches; 0 when it is not on a match. */
  current: number;
  total: number;
  /** The result list was capped, the real total is higher. */
  more: boolean;
}

export function counterFor(result: FindResult, active: CellPosition): FindCounter {
  return { current: indexOfActive(result.matches, active) + 1, total: result.matches.length, more: result.truncated };
}

/** Cell keys (`row:col`) of the matches on one sheet, for the grid highlight. */
export function hitKeysForSheet(matches: readonly FindMatch[], sheetIndex: number): Set<string> {
  const keys = new Set<string>();
  for (const m of matches) if (m.sheet === sheetIndex) keys.add(cellKey(m.row, m.col));
  return keys;
}

/** Plan for "Replace": only the cell the bar is currently on, and only when it is a match. */
export function planReplaceCurrent(
  workbook: Workbook,
  matches: readonly FindMatch[],
  active: CellPosition,
  query: string,
  replacement: string,
  options: FindOptions,
): ReplacePlan | null {
  if (indexOfActive(matches, active) < 0) return null;
  return replaceOne(workbook, active, query, replacement, options);
}

export function planReplaceAll(
  workbook: Workbook,
  query: string,
  replacement: string,
  settings: FindSettings,
  scope: FindScope,
): ReplacePlan {
  return replaceAll(workbook, scopeTarget(settings, scope), query, replacement, toFindOptions(settings, scope));
}

export interface PlanSummary {
  cells: number;
  occurrences: number;
  skipped: number;
}

export function summarizePlan(plan: ReplacePlan): PlanSummary {
  // 'no-change' is not a user-visible skip: the cell simply stays as it is.
  const skipped = plan.skipped.filter((s) => s.reason !== 'no-change').length;
  return { cells: plan.edits.length, occurrences: plan.count, skipped };
}
