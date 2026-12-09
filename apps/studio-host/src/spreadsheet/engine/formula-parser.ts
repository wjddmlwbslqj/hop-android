import { colNameToIndex } from './col-names';

export type AstNode =
  | { kind: 'number'; value: number }
  | { kind: 'string'; value: string }
  | { kind: 'boolean'; value: boolean }
  | { kind: 'error'; value: string }
  | { kind: 'ref'; sheet?: string; ref: string }
  | { kind: 'range'; sheet?: string; start: string; end: string }
  | { kind: 'unary'; op: '+' | '-'; expr: AstNode }
  | { kind: 'percent'; expr: AstNode }
  | { kind: 'binary'; op: string; left: AstNode; right: AstNode }
  | { kind: 'call'; name: string; args: AstNode[] };

export interface FormulaRefSpan {
  start: number;
  end: number;
  sheet?: string;
  range: string;
  color: string;
}

/** 6 high-contrast reference highlight colors for formula dependency ranges. */
export const FORMULA_REF_PALETTE = [
  '#2563EB',
  '#DC2626',
  '#7C3AED',
  '#059669',
  '#D97706',
  '#DB2777',
] as const;

export type TokenKind =
  | 'num'
  | 'str'
  | 'bool'
  | 'err'
  | 'ident'
  | 'quotedSheet'
  | 'op'
  | 'lparen'
  | 'rparen'
  | 'comma'
  | 'colon'
  | 'bang'
  | 'eof';

export interface Token {
  kind: TokenKind;
  value: string;
  start: number;
  end: number;
}

function isCellLikeIdent(ident: string): boolean {
  const m = /^\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})$/.exec(ident);
  if (!m) return false;
  const col = colNameToIndex(m[1]);
  const row = Number.parseInt(m[2], 10);
  return col >= 0 && col <= 16383 && row >= 1 && row <= 1048576;
}

export function tokenizeFormula(formula: string): Token[] {
  const src = formula.startsWith('=') ? formula.slice(1) : formula;
  const offset = formula.startsWith('=') ? 1 : 0;
  const tokens: Token[] = [];
  let i = 0;

  while (i < src.length) {
    const ch = src[i];
    if (/\s/.test(ch)) {
      i += 1;
      continue;
    }

    const start = i + offset;
    if (ch === '"') {
      let val = '';
      i += 1;
      while (i < src.length) {
        if (src[i] === '"') {
          if (src[i + 1] === '"') {
            val += '"';
            i += 2;
            continue;
          }
          i += 1;
          break;
        }
        val += src[i];
        i += 1;
      }
      tokens.push({ kind: 'str', value: val, start, end: i + offset });
      continue;
    }

    if (ch === "'") {
      let val = '';
      i += 1;
      while (i < src.length) {
        if (src[i] === "'") {
          if (src[i + 1] === "'") {
            val += "'";
            i += 2;
            continue;
          }
          i += 1;
          break;
        }
        val += src[i];
        i += 1;
      }
      tokens.push({ kind: 'quotedSheet', value: val, start, end: i + offset });
      continue;
    }

    if (ch === '#') {
      const m = /^#[A-Z0-9/]+[!?]?/.exec(src.slice(i));
      if (m) {
        i += m[0].length;
        tokens.push({ kind: 'err', value: m[0], start, end: i + offset });
        continue;
      }
    }

    if (/[0-9]/.test(ch) || (ch === '.' && /[0-9]/.test(src[i + 1] ?? ''))) {
      const m = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/.exec(src.slice(i));
      if (m) {
        i += m[0].length;
        tokens.push({ kind: 'num', value: m[0], start, end: i + offset });
        continue;
      }
    }

    const two = src.slice(i, i + 2);
    if (two === '<=' || two === '>=' || two === '<>') {
      i += 2;
      tokens.push({ kind: 'op', value: two, start, end: i + offset });
      continue;
    }

    if (ch === '(') {
      i += 1;
      tokens.push({ kind: 'lparen', value: '(', start, end: i + offset });
      continue;
    }
    if (ch === ')') {
      i += 1;
      tokens.push({ kind: 'rparen', value: ')', start, end: i + offset });
      continue;
    }
    if (ch === ',' || ch === ';') {
      i += 1;
      tokens.push({ kind: 'comma', value: ch, start, end: i + offset });
      continue;
    }
    if (ch === ':') {
      i += 1;
      tokens.push({ kind: 'colon', value: ':', start, end: i + offset });
      continue;
    }
    if (ch === '!') {
      i += 1;
      tokens.push({ kind: 'bang', value: '!', start, end: i + offset });
      continue;
    }
    if ('+-*/^&=<>%'.includes(ch)) {
      i += 1;
      tokens.push({ kind: 'op', value: ch, start, end: i + offset });
      continue;
    }

    if (/[A-Za-z_$\u00C0-\uD7AF]/.test(ch)) {
      const m = /^[A-Za-z0-9_.$\u00C0-\uD7AF]+/.exec(src.slice(i));
      const word = m ? m[0] : ch;
      i += word.length;
      const upper = word.toUpperCase();
      if ((upper === 'TRUE' || upper === 'FALSE') && src[i] !== '(' && src[i] !== '!') {
        tokens.push({ kind: 'bool', value: upper, start, end: i + offset });
      } else {
        tokens.push({ kind: 'ident', value: word, start, end: i + offset });
      }
      continue;
    }

    i += 1;
  }

  tokens.push({ kind: 'eof', value: '', start: src.length + offset, end: src.length + offset });
  return tokens;
}

export function extractFormulaRefs(formula: string): FormulaRefSpan[] {
  if (!formula.startsWith('=')) return [];
  const tokens = tokenizeFormula(formula);
  const spans: FormulaRefSpan[] = [];
  let idx = 0;

  while (idx < tokens.length) {
    const tok = tokens[idx];
    let sheet: string | undefined;
    let spanStart = tok.start;
    let refTok: Token | null = null;

    if ((tok.kind === 'quotedSheet' || tok.kind === 'ident') && tokens[idx + 1]?.kind === 'bang') {
      sheet = tok.value;
      if (tokens[idx + 2]?.kind === 'ident' && isCellLikeIdent(tokens[idx + 2].value)) {
        refTok = tokens[idx + 2];
        idx += 2;
      }
    } else if (tok.kind === 'ident' && isCellLikeIdent(tok.value) && tokens[idx + 1]?.kind !== 'lparen') {
      refTok = tok;
    }

    if (refTok) {
      if (tokens[idx + 1]?.kind === 'colon' && tokens[idx + 2]?.kind === 'ident' && isCellLikeIdent(tokens[idx + 2].value)) {
        const endTok = tokens[idx + 2];
        const color = FORMULA_REF_PALETTE[spans.length % FORMULA_REF_PALETTE.length];
        spans.push({
          start: spanStart,
          end: endTok.end,
          ...(sheet ? { sheet } : {}),
          range: `${refTok.value}:${endTok.value}`,
          color,
        });
        idx += 3;
        continue;
      }
      const color = FORMULA_REF_PALETTE[spans.length % FORMULA_REF_PALETTE.length];
      spans.push({
        start: spanStart,
        end: refTok.end,
        ...(sheet ? { sheet } : {}),
        range: refTok.value,
        color,
      });
    }
    idx += 1;
  }

  return spans;
}

export function parseFormulaAst(formula: string): AstNode {
  const tokens = tokenizeFormula(formula);
  let pos = 0;

  const peek = (): Token => tokens[pos] ?? tokens[tokens.length - 1];
  const consume = (): Token => {
    const cur = peek();
    if (cur.kind !== 'eof') pos += 1;
    return cur;
  };

  const parseComparison = (): AstNode => {
    let left = parseConcat();
    while (peek().kind === 'op' && ['=', '<>', '<', '<=', '>', '>='].includes(peek().value)) {
      const op = consume().value;
      const right = parseConcat();
      left = { kind: 'binary', op, left, right };
    }
    return left;
  };

  const parseConcat = (): AstNode => {
    let left = parseAddSub();
    while (peek().kind === 'op' && peek().value === '&') {
      consume();
      const right = parseAddSub();
      left = { kind: 'binary', op: '&', left, right };
    }
    return left;
  };

  const parseAddSub = (): AstNode => {
    let left = parseMulDiv();
    while (peek().kind === 'op' && (peek().value === '+' || peek().value === '-')) {
      const op = consume().value;
      const right = parseMulDiv();
      left = { kind: 'binary', op, left, right };
    }
    return left;
  };

  const parseMulDiv = (): AstNode => {
    let left = parsePower();
    while (peek().kind === 'op' && (peek().value === '*' || peek().value === '/')) {
      const op = consume().value;
      const right = parsePower();
      left = { kind: 'binary', op, left, right };
    }
    return left;
  };

  const parsePower = (): AstNode => {
    let left = parseUnary();
    if (peek().kind === 'op' && peek().value === '^') {
      consume();
      const right = parsePower();
      left = { kind: 'binary', op: '^', left, right };
    }
    return left;
  };

  const parseUnary = (): AstNode => {
    if (peek().kind === 'op' && (peek().value === '+' || peek().value === '-')) {
      const op = consume().value as '+' | '-';
      return { kind: 'unary', op, expr: parseUnary() };
    }
    return parsePostfix();
  };

  const parsePostfix = (): AstNode => {
    let node = parsePrimary();
    while (peek().kind === 'op' && peek().value === '%') {
      consume();
      node = { kind: 'percent', expr: node };
    }
    return node;
  };

  const parsePrimary = (): AstNode => {
    const tok = peek();
    if (tok.kind === 'num' && /^\d+$/.test(tok.value) && tokens[pos + 1]?.kind === 'colon' && /^\$?\d+$/.test(tokens[pos + 2]?.value ?? '')) {
      // Whole rows: `1:1`, `2:5` (the end may carry a `$`).
      consume();
      consume();
      return { kind: 'range', start: tok.value, end: consume().value };
    }
    if (tok.kind === 'num') {
      consume();
      return { kind: 'number', value: Number(tok.value) };
    }
    if (tok.kind === 'str') {
      consume();
      return { kind: 'string', value: tok.value };
    }
    if (tok.kind === 'bool') {
      consume();
      return { kind: 'boolean', value: tok.value === 'TRUE' };
    }
    if (tok.kind === 'err') {
      consume();
      return { kind: 'error', value: tok.value };
    }
    if (tok.kind === 'lparen') {
      consume();
      const inner = parseComparison();
      if (peek().kind === 'rparen') consume();
      return inner;
    }

    if ((tok.kind === 'quotedSheet' || tok.kind === 'ident') && tokens[pos + 1]?.kind === 'bang') {
      const sheet = consume().value;
      consume(); // '!'
      const target = consume();
      if (peek().kind === 'colon') {
        consume();
        const endTok = consume();
        return { kind: 'range', sheet, start: target.value, end: endTok.value };
      }
      return { kind: 'ref', sheet, ref: target.value };
    }

    if (tok.kind === 'ident') {
      consume();
      if (peek().kind === 'lparen') {
        consume();
        const args: AstNode[] = [];
        if (peek().kind !== 'rparen') {
          args.push(parseComparison());
          while (peek().kind === 'comma') {
            consume();
            args.push(parseComparison());
          }
        }
        if (peek().kind === 'rparen') consume();
        return { kind: 'call', name: tok.value.toUpperCase(), args };
      }
      if (peek().kind === 'colon') {
        consume();
        const endTok = consume();
        return { kind: 'range', start: tok.value, end: endTok.value };
      }
      if (isCellLikeIdent(tok.value)) {
        return { kind: 'ref', ref: tok.value };
      }
      return { kind: 'error', value: '#NAME?' };
    }

    consume();
    return { kind: 'error', value: '#VALUE!' };
  };

  return parseComparison();
}
