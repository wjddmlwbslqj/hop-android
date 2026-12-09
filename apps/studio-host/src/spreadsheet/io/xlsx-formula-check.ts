/**
 * Syntax check for formula text that is about to be stored in `<f>`.
 *
 * Excel refuses to load ("We found a problem with some content ...") a worksheet whose `<f>` cannot be
 * parsed, so anything HOP typed that is not a well-formed Excel formula must never reach the file. The
 * check accepts the full Excel grammar that matters for storage (function calls with empty arguments,
 * references of every shape, 3-D and external references, structured references, array constants, unions,
 * the intersection operator) and rejects only text that cannot be parsed at all: unbalanced
 * parentheses/quotes, dangling operators (`SUM(A1:)`), adjacent operands, stray characters.
 * An unknown function or name is NOT a syntax error: Excel stores those and evaluates them to `#NAME?`.
 */

/** Hard limits of the file format (a longer / deeper formula makes Excel reject the part). */
export const MAX_FORMULA_LENGTH = 8192;
const MAX_NESTING = 64;
const MAX_ARGUMENTS = 255;

type TokenKind = 'num' | 'str' | 'err' | 'word' | 'array' | 'op' | 'lparen' | 'rparen' | 'comma' | 'colon' | 'bang' | 'pct' | 'end';

interface Token {
  kind: TokenKind;
  value: string;
  /** whitespace separated this token from the previous one */
  spaced: boolean;
  /** token directly followed by `(` (function call) */
  call: boolean;
}

const WORD_START = /[\p{L}_\\$]/u;
const WORD_CHAR = /[\p{L}\p{N}_.\\$?]/u;
const ERROR_LITERAL = /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|UNKNOWN!|EXTERNAL!|PYTHON!)/i;
const ARRAY_ITEM = /^(?:[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?|"(?:[^"]|"")*"|TRUE|FALSE|#[A-Za-z0-9/]+[!?]?)$/i;

function endOfQuoted(text: string, start: number, quote: string): number {
  let i = start + 1;
  while (i < text.length) {
    if (text[i] !== quote) i += 1;
    else if (text[i + 1] === quote) i += 2;
    else return i + 1;
  }
  return -1;
}

function endOfBrackets(text: string, start: number): number {
  let depth = 0;
  for (let i = start; i < text.length; i += 1) {
    if (text[i] === '[') depth += 1;
    else if (text[i] === ']' && --depth === 0) return i + 1;
  }
  return -1;
}

function validArrayConstant(inner: string): boolean {
  if (inner.trim() === '') return false;
  return inner.split(';').every((row) => {
    const items = splitArrayRow(row);
    return items !== null && items.length > 0 && items.every((item) => ARRAY_ITEM.test(item.trim()));
  });
}

/** Splits one array-constant row on commas that are outside string literals. */
function splitArrayRow(row: string): string[] | null {
  const items: string[] = [];
  let current = '';
  for (let i = 0; i < row.length; i += 1) {
    if (row[i] === '"') {
      const end = endOfQuoted(row, i, '"');
      if (end < 0) return null;
      current += row.slice(i, end);
      i = end - 1;
    } else if (row[i] === ',') {
      items.push(current);
      current = '';
    } else {
      current += row[i];
    }
  }
  items.push(current);
  return items;
}

const SINGLE: Record<string, TokenKind | undefined> = {
  '(': 'lparen',
  ')': 'rparen',
  ',': 'comma',
  ':': 'colon',
  '!': 'bang',
  '%': 'pct',
  ...Object.fromEntries([...'+-*/^&=<>'].map((op) => [op, 'op'])),
};

interface Scanned {
  kind: TokenKind;
  end: number;
}

/** Names, references, quoted sheet names and `[...]` parts (structured / external references) run together. */
function scanWord(text: string, start: number): Scanned | null {
  let end = start;
  for (;;) {
    const quoted = text[end] === "'" ? endOfQuoted(text, end, "'") : text[end] === '[' ? endOfBrackets(text, end) : end;
    if (quoted < 0) return null;
    if (quoted !== end) end = quoted;
    else if (end < text.length && (end === start ? WORD_START : WORD_CHAR).test(text[end])) end += 1;
    else return { kind: 'word', end };
  }
}

/** One token starting at `i` (not whitespace); null when the character cannot start a token or the token is malformed. */
function scanToken(text: string, i: number): Scanned | null {
  const ch = text[i];
  if (ch === '"') {
    const end = endOfQuoted(text, i, '"');
    return end < 0 ? null : { kind: 'str', end };
  }
  if (ch === "'" || ch === '[' || WORD_START.test(ch)) return scanWord(text, i);
  if (/[0-9]/.test(ch) || (ch === '.' && /[0-9]/.test(text[i + 1] ?? ''))) {
    const m = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/.exec(text.slice(i));
    return m ? { kind: 'num', end: i + m[0].length } : null;
  }
  if (ch === '#') {
    const m = ERROR_LITERAL.exec(text.slice(i));
    return m ? { kind: 'err', end: i + m[0].length } : null;
  }
  if (ch === '{') {
    const end = text.indexOf('}', i);
    return end < 0 || !validArrayConstant(text.slice(i + 1, end)) ? null : { kind: 'array', end: end + 1 };
  }
  const two = text.slice(i, i + 2);
  if (two === '<=' || two === '>=' || two === '<>') return { kind: 'op', end: i + 2 };
  const kind = SINGLE[ch];
  return kind ? { kind, end: i + 1 } : null;
}

/** Splits `text` into tokens; `null` when it contains something that cannot be a token at all. */
function tokenize(text: string): Token[] | null {
  const tokens: Token[] = [];
  let i = 0;
  let spaced = false;
  while (i < text.length) {
    if (' \t\n\r'.includes(text[i])) {
      spaced = true;
      i += 1;
      continue;
    }
    const scanned = scanToken(text, i);
    if (!scanned) return null;
    tokens.push({ kind: scanned.kind, value: text.slice(i, scanned.end), spaced, call: scanned.kind === 'word' && text[scanned.end] === '(' });
    spaced = false;
    i = scanned.end;
  }
  tokens.push({ kind: 'end', value: '', spaced, call: false });
  return tokens;
}

class Parser {
  private pos = 0;
  private depth = 0;

  constructor(private readonly tokens: Token[]) {}

  private peek(): Token {
    return this.tokens[this.pos];
  }

  private take(): Token {
    const token = this.tokens[this.pos];
    if (token.kind !== 'end') this.pos += 1;
    return token;
  }

  parseAll(): boolean {
    return this.expression() && this.peek().kind === 'end';
  }

  private expression(): boolean {
    if (this.depth >= MAX_NESTING) return false;
    this.depth += 1;
    const ok = this.binary(0);
    this.depth -= 1;
    return ok;
  }

  /** Precedence climbing: comparison, `&`, `+ -`, `* /`, `^` (all left associative like Excel). */
  private binary(level: number): boolean {
    const levels = [['=', '<>', '<', '<=', '>', '>='], ['&'], ['+', '-'], ['*', '/'], ['^']];
    if (level >= levels.length) return this.unary();
    if (!this.binary(level + 1)) return false;
    while (this.peek().kind === 'op' && levels[level].includes(this.peek().value)) {
      this.take();
      if (!this.binary(level + 1)) return false;
    }
    return true;
  }

  private unary(): boolean {
    while (this.peek().kind === 'op' && (this.peek().value === '+' || this.peek().value === '-')) this.take();
    return this.rangeChain();
  }

  /** operand (':' operand | whitespace operand)* '%'* */
  private rangeChain(): boolean {
    if (!this.operand()) return false;
    for (;;) {
      const next = this.peek();
      if (next.kind === 'colon') {
        this.take();
        if (!this.operand()) return false;
      } else if (next.kind === 'pct') {
        this.take();
      } else if (next.spaced && this.startsOperand(next) && next.kind !== 'num' && next.kind !== 'str') {
        // intersection of two references (`A1:B5 B2:C9`)
        if (!this.operand()) return false;
      } else {
        return true;
      }
    }
  }

  private startsOperand(token: Token): boolean {
    return token.kind === 'word' || token.kind === 'lparen' || token.kind === 'array' || token.kind === 'err' || token.kind === 'num' || token.kind === 'str';
  }

  private operand(): boolean {
    const token = this.peek();
    switch (token.kind) {
      case 'num':
      case 'str':
      case 'err':
      case 'array':
        this.take();
        return true;
      case 'lparen':
        return this.parenthesized();
      case 'word':
        return this.word();
      default:
        return false;
    }
  }

  private word(): boolean {
    const token = this.take();
    if (token.call) return this.call();
    if (this.peek().kind !== 'bang') return true;
    // sheet-qualified reference: `Sheet1!A1`, `'My Sheet'!A:A`, `Sheet1!Name`, `Sheet1!1:1`
    this.take();
    const target = this.peek();
    if (target.kind === 'num' || (target.kind === 'word' && !target.call)) {
      this.take();
      return true;
    }
    return false;
  }

  private parenthesized(): boolean {
    this.take();
    if (!this.expression()) return false;
    while (this.peek().kind === 'comma') {
      this.take();
      if (!this.expression()) return false;
    }
    return this.take().kind === 'rparen';
  }

  private call(): boolean {
    this.take(); // '('
    let args = 0;
    if (this.peek().kind === 'rparen') {
      this.take();
      return true;
    }
    for (;;) {
      args += 1;
      if (args > MAX_ARGUMENTS) return false;
      const next = this.peek().kind;
      if (next !== 'comma' && next !== 'rparen' && !this.expression()) return false; // empty arguments are legal: IF(A1,,2)
      const sep = this.take();
      if (sep.kind === 'rparen') return true;
      if (sep.kind !== 'comma') return false;
    }
  }
}

/** True when `body` (a formula WITHOUT the leading `=`) can be stored in `<f>`. */
export function isStorableFormula(body: string): boolean {
  const text = body.trim();
  if (text === '' || text.length > MAX_FORMULA_LENGTH) return false;
  const tokens = tokenize(text);
  return tokens !== null && new Parser(tokens).parseAll();
}
