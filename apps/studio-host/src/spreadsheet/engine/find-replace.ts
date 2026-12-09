import type { RangeCoord } from './cell-ref';
import { formatCellValue, parseUserInput } from './number-format';
import { createTextMatcher, type TextMatcher } from './text-matcher';
import {
  getCell,
  isCellError,
  parseCellKey,
  type CellData,
  type Workbook,
  type Worksheet,
} from './workbook-model';

/**
 * Pure find / replace planning for the sheet workspace.
 *
 * Nothing here mutates the workbook: `replaceOne` / `replaceAll` return a PLAN of cell edits
 * (`before` / `after` are the raw strings a user would type) that the host applies through its
 * normal edit path inside a single history step.
 */
export interface FindOptions {
  matchCase?: boolean;
  /** Entire cell content must equal the query. */
  wholeCell?: boolean;
  /** Search the cell's raw content: formula text, or the typed constant. Default true. */
  inFormulas?: boolean;
  /** Search the displayed (formatted) text, including formula results. Default true. */
  inValues?: boolean;
  /** 'selection' restricts a single-sheet search to `selection`; ignored for the 'all' scope. */
  within?: 'sheet' | 'selection';
  selection?: RangeCoord;
  /** Cap on reported matches (default 10 000). */
  maxMatches?: number;
}

export interface FindMatch {
  sheet: number;
  row: number;
  col: number;
  /** 'formula' when the formula text matched, otherwise 'value'. */
  kind: 'value' | 'formula';
  /** The string that matched: formula/raw text or the displayed text. */
  text: string;
  matchedIn: 'raw' | 'display';
}

export interface FindResult {
  matches: FindMatch[];
  /** True when more matches existed than `maxMatches`. */
  truncated: boolean;
}

export type SkipReason = 'formula-result' | 'error-value' | 'number-reparse' | 'no-change';

export interface CellEdit {
  sheet: number;
  row: number;
  col: number;
  before: string;
  after: string;
}

export interface SkippedMatch {
  sheet: number;
  row: number;
  col: number;
  reason: SkipReason;
}

export interface ReplacePlan {
  edits: CellEdit[];
  /** Total number of occurrences replaced across all edits. */
  count: number;
  skipped: SkippedMatch[];
  truncated: boolean;
}

export interface CellPosition {
  sheet: number;
  row: number;
  col: number;
}

export { createTextMatcher, replaceInText, type TextMatcher } from './text-matcher';

const DEFAULT_MAX_MATCHES = 10_000;
const REPLACE_SCAN_LIMIT = 500_000;

interface ScanCell {
  row: number;
  col: number;
  cell: CellData;
}

function cellsInOrder(sheet: Worksheet, within?: RangeCoord): ScanCell[] {
  const out: ScanCell[] = [];
  for (const [key, cell] of Object.entries(sheet.cells)) {
    const pos = parseCellKey(key);
    if (!pos) continue;
    if (within && (pos.row < within.startRow || pos.row > within.endRow || pos.col < within.startCol || pos.col > within.endCol)) {
      continue;
    }
    out.push({ row: pos.row, col: pos.col, cell });
  }
  return out.sort((a, b) => a.row - b.row || a.col - b.col);
}

function displayText(cell: CellData): string {
  return formatCellValue(cell.value, cell.style?.numFmt).text;
}

function matchCell(
  cell: CellData,
  matcher: TextMatcher,
  opts: FindOptions,
): Pick<FindMatch, 'kind' | 'text' | 'matchedIn'> | null {
  if (opts.inFormulas !== false && cell.raw !== '' && matcher.test(cell.raw)) {
    return { kind: cell.raw.startsWith('=') ? 'formula' : 'value', text: cell.raw, matchedIn: 'raw' };
  }
  if (opts.inValues !== false) {
    const shown = displayText(cell);
    if (shown !== '' && matcher.test(shown)) return { kind: 'value', text: shown, matchedIn: 'display' };
  }
  return null;
}

function sheetsToScan(workbook: Workbook, scope: number | 'all'): number[] {
  if (scope === 'all') return workbook.sheets.map((_s, i) => i);
  return scope >= 0 && scope < workbook.sheets.length ? [scope] : [];
}

function scanMatches(
  workbook: Workbook,
  scope: number | 'all',
  matcher: TextMatcher,
  opts: FindOptions,
  limit: number,
): FindResult {
  const matches: FindMatch[] = [];
  const restrict = scope !== 'all' && opts.within === 'selection' ? opts.selection : undefined;
  for (const sheetIndex of sheetsToScan(workbook, scope)) {
    for (const { row, col, cell } of cellsInOrder(workbook.sheets[sheetIndex], restrict)) {
      const hit = matchCell(cell, matcher, opts);
      if (!hit) continue;
      if (matches.length >= limit) return { matches, truncated: true };
      matches.push({ sheet: sheetIndex, row, col, ...hit });
    }
  }
  return { matches, truncated: false };
}

/**
 * Ordered matches (sheet order, then row-major). One entry per matching cell. An empty query
 * finds nothing. `scope` is a sheet index or 'all'.
 */
export function findMatches(
  workbook: Workbook,
  scope: number | 'all',
  query: string,
  opts: FindOptions = {},
): FindResult {
  const matcher = createTextMatcher(query, opts);
  if (!matcher) return { matches: [], truncated: false };
  return scanMatches(workbook, scope, matcher, opts, opts.maxMatches ?? DEFAULT_MAX_MATCHES);
}

function comparePos(a: CellPosition, b: CellPosition): number {
  return a.sheet - b.sheet || a.row - b.row || a.col - b.col;
}

/**
 * Index of the match to jump to from `active`, wrapping around. Direction 1 picks the first
 * match strictly after the active cell (or the first overall); -1 the last strictly before it
 * (or the last overall). `inclusive` also accepts a match at the active cell itself, which is
 * what typing a new query wants. Returns -1 when there are no matches.
 */
export function nextMatchIndex(
  matches: readonly CellPosition[],
  active: CellPosition | null | undefined,
  direction: 1 | -1,
  inclusive = false,
): number {
  if (matches.length === 0) return -1;
  if (!active) return direction === 1 ? 0 : matches.length - 1;
  if (direction === 1) {
    const idx = matches.findIndex((m) => (inclusive ? comparePos(m, active) >= 0 : comparePos(m, active) > 0));
    return idx === -1 ? 0 : idx;
  }
  for (let i = matches.length - 1; i >= 0; i -= 1) {
    if (inclusive ? comparePos(matches[i], active) <= 0 : comparePos(matches[i], active) < 0) return i;
  }
  return matches.length - 1;
}

type CellPlan = { edit: CellEdit; count: number } | { skip: SkipReason };

function planNumberFromDisplay(cell: CellData, matcher: TextMatcher, replacement: string): { after: string; count: number } | SkipReason {
  const shown = displayText(cell);
  const replaced = matcher.replace(shown, replacement);
  if (replaced.count === 0) return 'no-change';
  const parsed = parseUserInput(replaced.text);
  if (typeof parsed.value !== 'number' || !Number.isFinite(parsed.value)) return 'number-reparse';
  if (parsed.value === cell.value) return 'no-change';
  return { after: String(parsed.value), count: replaced.count };
}

type Replaced = { after: string; count: number };

/** Replacement for a match that exists only in the displayed text (no raw hit). */
function planFromDisplay(cell: CellData, matcher: TextMatcher, replacement: string): Replaced | SkipReason {
  if (cell.raw.startsWith('=')) return 'formula-result';
  if (isCellError(cell.value)) return 'error-value';
  if (typeof cell.value === 'number') return planNumberFromDisplay(cell, matcher, replacement);
  const shown = matcher.replace(displayText(cell), replacement);
  return { after: cell.raw.startsWith("'") ? `'${shown.text}` : shown.text, count: shown.count };
}

function planFromRaw(cell: CellData, matcher: TextMatcher, replacement: string): Replaced {
  const { text, count } = matcher.replace(cell.raw, replacement);
  return { after: text, count };
}

function planCell(position: CellPosition, cell: CellData, matcher: TextMatcher, replacement: string, opts: FindOptions): CellPlan {
  const rawHit = opts.inFormulas !== false && cell.raw !== '' && matcher.test(cell.raw);
  const planned = rawHit ? planFromRaw(cell, matcher, replacement) : planFromDisplay(cell, matcher, replacement);
  if (typeof planned === 'string') return { skip: planned };
  if (planned.count === 0 || planned.after === cell.raw) return { skip: 'no-change' };
  const edit: CellEdit = { sheet: position.sheet, row: position.row, col: position.col, before: cell.raw, after: planned.after };
  return { edit, count: planned.count };
}

function emptyPlan(truncated = false): ReplacePlan {
  return { edits: [], count: 0, skipped: [], truncated };
}

function addToPlan(plan: ReplacePlan, position: CellPosition, result: CellPlan): void {
  if ('skip' in result) {
    plan.skipped.push({ sheet: position.sheet, row: position.row, col: position.col, reason: result.skip });
    return;
  }
  plan.edits.push(result.edit);
  plan.count += result.count;
}

/** Plan for replacing every occurrence inside the one cell a match points at. */
export function replaceOne(
  workbook: Workbook,
  match: CellPosition,
  query: string,
  replacement: string,
  opts: FindOptions = {},
): ReplacePlan {
  const matcher = createTextMatcher(query, opts);
  const cell = workbook.sheets[match.sheet] ? getCell(workbook.sheets[match.sheet], match.row, match.col) : undefined;
  const plan = emptyPlan();
  if (!matcher || !cell || !matchCell(cell, matcher, opts)) return plan;
  addToPlan(plan, match, planCell(match, cell, matcher, replacement, opts));
  return plan;
}

/**
 * Plan for replacing every match in `scope` (a sheet index or 'all'). Formula and constant
 * text is rewritten in its raw form; display-only matches (formula results, error values,
 * numbers that no longer parse) are reported in `skipped` and never touched.
 */
export function replaceAll(
  workbook: Workbook,
  scope: number | 'all',
  query: string,
  replacement: string,
  opts: FindOptions = {},
): ReplacePlan {
  const matcher = createTextMatcher(query, opts);
  if (!matcher) return emptyPlan();
  const found = scanMatches(workbook, scope, matcher, opts, REPLACE_SCAN_LIMIT);
  const plan = emptyPlan(found.truncated);
  for (const m of found.matches) {
    const cell = getCell(workbook.sheets[m.sheet], m.row, m.col);
    if (cell) addToPlan(plan, m, planCell(m, cell, matcher, replacement, opts));
  }
  return plan;
}
