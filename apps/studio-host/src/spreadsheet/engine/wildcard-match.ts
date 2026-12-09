/**
 * Spreadsheet wildcard matching for COUNTIF / SUMIF / MATCH criteria: `*` = any run of characters,
 * `?` = exactly one character, `~*` `~?` `~~` = the literal character. Case-insensitive.
 *
 * This is an own iterative matcher on purpose: criteria come from workbook files, and a regular
 * expression built from them (`a*a*a*...b`) backtracks exponentially and freezes the UI. The
 * two-pointer algorithm below never revisits more than O(text x pattern) positions.
 */
export const MAX_WILDCARD_PATTERN_CHARS = 255;

const ANY_ONE = -1;
const ANY_RUN = -2;

/** A pattern as code points; negative entries are the wildcards. */
export type WildcardPattern = readonly number[];

/** True when the text uses wildcard syntax at all (otherwise plain equality is enough). */
export function hasWildcardSyntax(criteria: string): boolean {
  return /[*?]|~[~*?]/.test(criteria);
}

function foldCase(text: string): number[] {
  const out: number[] = [];
  for (const ch of text.toLowerCase()) out.push(ch.codePointAt(0) as number);
  return out;
}

/** Compiles the criteria text; null when it is longer than {@link MAX_WILDCARD_PATTERN_CHARS}. */
export function compileWildcard(criteria: string): WildcardPattern | null {
  if (criteria.length > MAX_WILDCARD_PATTERN_CHARS) return null;
  const source = Array.from(criteria);
  const out: number[] = [];
  for (let i = 0; i < source.length; i += 1) {
    const ch = source[i];
    if (ch === '~' && i + 1 < source.length && '*?~'.includes(source[i + 1])) {
      i += 1;
      out.push(...foldCase(source[i]));
    } else if (ch === '*') {
      if (out[out.length - 1] !== ANY_RUN) out.push(ANY_RUN);
    } else if (ch === '?') {
      out.push(ANY_ONE);
    } else {
      out.push(...foldCase(ch));
    }
  }
  return out;
}

/** Whole-text match of `text` against a compiled pattern. */
export function wildcardTest(pattern: WildcardPattern, text: string): boolean {
  const chars = foldCase(text);
  let p = 0;
  let t = 0;
  let starAt = -1;
  let resumeAt = 0;
  while (t < chars.length) {
    const want = p < pattern.length ? pattern[p] : undefined;
    if (want === ANY_RUN) {
      starAt = p;
      p += 1;
      resumeAt = t;
    } else if (want !== undefined && (want === ANY_ONE || want === chars[t])) {
      p += 1;
      t += 1;
    } else if (starAt >= 0) {
      // Let the last `*` swallow one more character and retry after it.
      resumeAt += 1;
      t = resumeAt;
      p = starAt + 1;
    } else {
      return false;
    }
  }
  while (p < pattern.length && pattern[p] === ANY_RUN) p += 1;
  return p === pattern.length;
}

const CACHE_LIMIT = 64;
const cache = new Map<string, WildcardPattern | null>();

/** `criteria` against `text`; criteria is compiled once and reused for the cells of a range. */
export function wildcardMatches(criteria: string, text: string): boolean {
  let pattern = cache.get(criteria);
  if (pattern === undefined) {
    pattern = compileWildcard(criteria);
    if (cache.size >= CACHE_LIMIT) cache.clear();
    cache.set(criteria, pattern);
  }
  return pattern !== null && wildcardTest(pattern, text);
}
