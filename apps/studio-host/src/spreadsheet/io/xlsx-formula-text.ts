/**
 * Formula text as stored in a worksheet part (`<f>`) <-> formula text as HOP edits it (`=...`).
 *
 * Two differences matter for Excel compatibility:
 *  - Functions added after Excel 2007 are stored with a prefix (`_xlfn.CONCAT`, `_xlfn._xlws.FILTER`). Excel
 *    shows `#NAME?` for a future function written WITHOUT the prefix, and HOP's engine does not know the
 *    prefixed spelling, so the prefix is stripped on read and added again on write.
 *  - HOP accepts `;` as an argument separator (localized spelling); the file format only knows `,`.
 *
 * The scanner is token aware: string literals, quoted sheet names and `[...]` groups are copied verbatim.
 */

/** Functions Excel stores with `_xlfn.` (the list Excel itself uses; the engine implements only some of them). */
const FUTURE_FUNCTIONS = new Set(
  (
    'ACOT ACOTH AGGREGATE ANCHORARRAY ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV ' +
    'BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV ' +
    'CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P ' +
    'COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ENCODEURL ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV ' +
    'F.INV.RT F.TEST FILTER FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY ' +
    'FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS HSTACK HYPGEOM.DIST ' +
    'IFNA IFS IMAGE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOMITTED ISOWEEKNUM LAMBDA LET ' +
    'LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NORM.DIST NORM.INV ' +
    'NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA ' +
    'PHI POISSON.DIST QUARTILE.EXC QUARTILE.INC QUERYSTRING RANDARRAY RANK.AVG RANK.EQ REDUCE RRI SCAN SEC SECH SEQUENCE ' +
    'SHEET SHEETS SKEW.P SORT SORTBY STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER ' +
    'TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST ' +
    'WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST'
  ).split(' '),
);

/** The few future functions that live in the "web service" family and carry a second prefix. */
const WEB_SERVICE_FUNCTIONS = new Set(['FILTER', 'SORT']);

const FUTURE_PREFIX = '_xlfn.';
const WEB_SERVICE_PREFIX = '_xlws.';

export function isFutureFunction(name: string): boolean {
  return FUTURE_FUNCTIONS.has(name.toUpperCase());
}

/** `_xlfn._xlws.FILTER` / `_xlfn.IFS` / `_xlws.SORT` -> `FILTER` / `IFS` / `SORT` (unknown prefixed names stay as they are). */
export function stripFunctionPrefix(name: string): string {
  let rest = name;
  const lower = rest.toLowerCase();
  if (lower.startsWith(FUTURE_PREFIX)) rest = rest.slice(FUTURE_PREFIX.length);
  if (rest.toLowerCase().startsWith(WEB_SERVICE_PREFIX)) rest = rest.slice(WEB_SERVICE_PREFIX.length);
  if (rest === name) return name;
  return isFutureFunction(rest) ? rest.toUpperCase() : name;
}

/** `ifs` -> `_xlfn.IFS`, `filter` -> `_xlfn._xlws.FILTER`; every other name is returned unchanged. */
export function addFunctionPrefix(name: string): string {
  const upper = name.toUpperCase();
  if (!FUTURE_FUNCTIONS.has(upper)) return name;
  return `${FUTURE_PREFIX}${WEB_SERVICE_FUNCTIONS.has(upper) ? WEB_SERVICE_PREFIX : ''}${upper}`;
}

const WORD_CHAR = /[\p{L}\p{N}_.\\$?]/u;
const WORD_START = /[\p{L}_\\]/u;

function copyQuoted(text: string, start: number, quote: string): number {
  let i = start + 1;
  while (i < text.length) {
    if (text[i] === quote) {
      if (text[i + 1] === quote) i += 2;
      else return i + 1;
    } else {
      i += 1;
    }
  }
  return text.length;
}

function copyBracketGroup(text: string, start: number): number {
  let depth = 0;
  for (let i = start; i < text.length; i += 1) {
    if (text[i] === '[') depth += 1;
    else if (text[i] === ']') {
      depth -= 1;
      if (depth === 0) return i + 1;
    }
  }
  return text.length;
}

function isFollowedByParen(text: string, index: number): boolean {
  return text[index] === '(';
}

interface ScanOptions {
  mapFunction: (name: string) => string;
  /** Replace `;` outside array constants by `,`. */
  normalizeSeparators: boolean;
}

/** Rewrites function names (and optionally argument separators) of a formula body without touching literals. */
function scanFormula(body: string, options: ScanOptions): string {
  let out = '';
  let braceDepth = 0;
  let i = 0;
  while (i < body.length) {
    const ch = body[i];
    if (ch === '"' || ch === "'") {
      const end = copyQuoted(body, i, ch);
      out += body.slice(i, end);
      i = end;
    } else if (ch === '[') {
      const end = copyBracketGroup(body, i);
      out += body.slice(i, end);
      i = end;
    } else if (/[0-9]/.test(ch) || (ch === '.' && /[0-9]/.test(body[i + 1] ?? ''))) {
      const m = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/.exec(body.slice(i));
      const len = m ? m[0].length : 1;
      out += body.slice(i, i + len);
      i += len;
    } else if (WORD_START.test(ch)) {
      let end = i + 1;
      while (end < body.length && (WORD_CHAR.test(body[end]) || body[end] === '[')) {
        end = body[end] === '[' ? copyBracketGroup(body, end) : end + 1;
      }
      const word = body.slice(i, end);
      out += isFollowedByParen(body, end) ? options.mapFunction(word) : word;
      i = end;
    } else {
      if (ch === '{') braceDepth += 1;
      else if (ch === '}') braceDepth = Math.max(0, braceDepth - 1);
      out += ch === ';' && braceDepth === 0 && options.normalizeSeparators ? ',' : ch;
      i += 1;
    }
  }
  return out;
}

/** HOP formula (`=SUM(A1;B1)`) -> text for `<f>` (no `=`, future functions prefixed, `,` separators). */
export function toFileFormula(raw: string): string {
  const body = raw.startsWith('=') ? raw.slice(1) : raw;
  return scanFormula(body.trim(), { mapFunction: addFunctionPrefix, normalizeSeparators: true });
}

/** `<f>` text -> HOP formula (`=`-prefixed, known future-function prefixes removed). */
export function fromFileFormula(fileText: string): string {
  const body = fileText.startsWith('=') ? fileText.slice(1) : fileText;
  return `=${scanFormula(body, { mapFunction: stripFunctionPrefix, normalizeSeparators: false })}`;
}
