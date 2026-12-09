/**
 * Literal, Unicode-aware text matching used by find/replace: regexp metacharacters are escaped,
 * case folding uses the `iu` flags (Latin, Greek, Cyrillic, ...), and decomposed Hangul (NFD)
 * matches a composed (NFC) query.
 */
export interface MatcherOptions {
  matchCase?: boolean;
  /** Entire text must equal the query. */
  wholeCell?: boolean;
}

export interface TextMatcher {
  test(text: string): boolean;
  replace(text: string, replacement: string): { text: string; count: number };
}

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/** Literal, Unicode-aware matcher (case folding via `iu`, NFC-tolerant for decomposed Hangul). */
export function createTextMatcher(
  query: string,
  opts: MatcherOptions = {},
): TextMatcher | null {
  if (query === '') return null;
  const source = escapeRegExp(query.normalize('NFC'));
  const flags = opts.matchCase ? 'gu' : 'giu';
  const re = new RegExp(opts.wholeCell ? `^${source}$` : source, flags);
  const forms = (text: string): string[] => {
    const nfc = text.normalize('NFC');
    return nfc === text ? [text] : [text, nfc];
  };
  return {
    test(text) {
      return forms(text).some((form) => {
        re.lastIndex = 0;
        return re.test(form);
      });
    },
    replace(text, replacement) {
      for (const form of forms(text)) {
        let count = 0;
        re.lastIndex = 0;
        const out = form.replace(re, () => {
          count += 1;
          return replacement;
        });
        if (count > 0) return { text: out, count };
      }
      return { text, count: 0 };
    },
  };
}

/** Convenience wrapper: replaces every literal occurrence of `query` in `text`. */
export function replaceInText(
  text: string,
  query: string,
  replacement: string,
  opts: MatcherOptions = {},
): { text: string; count: number } {
  const matcher = createTextMatcher(query, opts);
  return matcher ? matcher.replace(text, replacement) : { text, count: 0 };
}
