import { colIndexToName, colNameToIndex } from './col-names';
import { tokenizeFormula, type Token } from './formula-parser';

/**
 * Reads and rewrites the cell references of a formula. Every feature that has to move a reference
 * (copy / fill / sort shifting, row-column insert and delete, sheet rename) goes through
 * {@link rewriteFormulaRefs}, so string literals, quoted sheet names, function names that look like
 * cells (`LOG10(`) and whole column / row references are handled in exactly one place.
 */
export const MAX_SHEET_ROW = 1_048_575;
export const MAX_SHEET_COL = 16_383;
/** What a reference becomes when its target no longer exists. */
export const REF_ERROR = '#REF!';

export interface CellPart {
  row: number;
  col: number;
  absRow: boolean;
  absCol: boolean;
}

export interface ColPart {
  col: number;
  abs: boolean;
}

export interface RowPart {
  row: number;
  abs: boolean;
}

/** `A1`, `A1:B2`, `A:C` (whole columns) or `1:3` (whole rows). Indexes are zero-based. */
export type RefShape =
  | { kind: 'cell'; a: CellPart }
  | { kind: 'range'; a: CellPart; b: CellPart }
  | { kind: 'cols'; a: ColPart; b: ColPart }
  | { kind: 'rows'; a: RowPart; b: RowPart };

export interface FormulaRef {
  /** Offsets of the whole reference in the formula text, sheet prefix included. */
  start: number;
  end: number;
  /** Offset where the cell / range text starts (just after `Sheet1!`). */
  shapeStart: number;
  /** Decoded sheet name; null when the reference is unqualified. */
  sheet: string | null;
  shape: RefShape;
}

const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})$/;
const COLUMN = /^(\$?)([A-Za-z]{1,3})$/;
const ROW = /^(\$?)([1-9]\d{0,6})$/;

function parseCell(text: string): CellPart | null {
  const m = CELL.exec(text);
  if (!m) return null;
  const col = colNameToIndex(m[2]);
  const row = Number.parseInt(m[4], 10) - 1;
  if (col < 0 || col > MAX_SHEET_COL || row > MAX_SHEET_ROW) return null;
  return { row, col, absRow: m[3] === '$', absCol: m[1] === '$' };
}

function parseColumn(text: string): ColPart | null {
  const m = COLUMN.exec(text);
  if (!m) return null;
  const col = colNameToIndex(m[2]);
  return col < 0 || col > MAX_SHEET_COL ? null : { col, abs: m[1] === '$' };
}

function parseRow(text: string): RowPart | null {
  const m = ROW.exec(text);
  if (!m) return null;
  const row = Number.parseInt(m[2], 10) - 1;
  return row > MAX_SHEET_ROW ? null : { row, abs: m[1] === '$' };
}

function isFunctionCall(tokens: Token[], index: number): boolean {
  return tokens[index + 1]?.kind === 'lparen';
}

function shapeAt(tokens: Token[], i: number): { shape: RefShape; last: number } | null {
  const first = tokens[i];
  if (!first || (first.kind !== 'ident' && first.kind !== 'num') || isFunctionCall(tokens, i)) return null;
  const colon = tokens[i + 1]?.kind === 'colon';
  const second = colon && (tokens[i + 2]?.kind === 'ident' || tokens[i + 2]?.kind === 'num') && !isFunctionCall(tokens, i + 2) ? tokens[i + 2] : null;
  if (first.kind === 'ident') {
    const a = parseCell(first.value);
    if (a) {
      const b = second ? parseCell(second.value) : null;
      return b ? { shape: { kind: 'range', a, b }, last: i + 2 } : { shape: { kind: 'cell', a }, last: i };
    }
    const ca = parseColumn(first.value);
    const cb = ca && second ? parseColumn(second.value) : null;
    if (ca && cb) return { shape: { kind: 'cols', a: ca, b: cb }, last: i + 2 };
  }
  const ra = parseRow(first.value);
  const rb = ra && second ? parseRow(second.value) : null;
  return ra && rb ? { shape: { kind: 'rows', a: ra, b: rb }, last: i + 2 } : null;
}

/** Every cell / range / whole-column / whole-row reference of the formula, in text order. */
export function scanFormulaRefs(formula: string): FormulaRef[] {
  const tokens = tokenizeFormula(formula);
  const refs: FormulaRef[] = [];
  for (let i = 0; i < tokens.length; i += 1) {
    const tok = tokens[i];
    const qualified = (tok.kind === 'quotedSheet' || tok.kind === 'ident') && tokens[i + 1]?.kind === 'bang';
    const at = qualified ? i + 2 : i;
    const hit = shapeAt(tokens, at);
    if (!hit) {
      if (qualified) i = at - 1;
      continue;
    }
    refs.push({
      start: tok.start,
      end: tokens[hit.last].end,
      shapeStart: tokens[at].start,
      sheet: qualified ? tok.value : null,
      shape: hit.shape,
    });
    i = hit.last;
  }
  return refs;
}

function cellText(p: CellPart): string {
  return `${p.absCol ? '$' : ''}${colIndexToName(p.col)}${p.absRow ? '$' : ''}${p.row + 1}`;
}

/** A1-style text of a shape (without a sheet prefix). */
export function formatShape(shape: RefShape): string {
  switch (shape.kind) {
    case 'cell':
      return cellText(shape.a);
    case 'range':
      return `${cellText(shape.a)}:${cellText(shape.b)}`;
    case 'cols': {
      const text = (p: ColPart) => `${p.abs ? '$' : ''}${colIndexToName(p.col)}`;
      return `${text(shape.a)}:${text(shape.b)}`;
    }
    case 'rows': {
      const text = (p: RowPart) => `${p.abs ? '$' : ''}${p.row + 1}`;
      return `${text(shape.a)}:${text(shape.b)}`;
    }
  }
}

/**
 * Rebuilds the formula with `rewrite(ref)` applied to every reference. Return the replacement text
 * for the WHOLE reference (prefix included) or null to keep it exactly as typed.
 */
export function rewriteFormulaRefs(formula: string, rewrite: (ref: FormulaRef) => string | null): string {
  let out = '';
  let cursor = 0;
  let changed = false;
  for (const ref of scanFormulaRefs(formula)) {
    const next = rewrite(ref);
    if (next === null) continue;
    out += formula.slice(cursor, ref.start) + next;
    cursor = ref.end;
    changed = true;
  }
  return changed ? out + formula.slice(cursor) : formula;
}

/** Text of the reference with a changed shape: the original sheet prefix is kept verbatim. */
export function withShape(formula: string, ref: FormulaRef, shape: RefShape | null): string {
  const prefix = formula.slice(ref.start, ref.shapeStart);
  return `${prefix}${shape ? formatShape(shape) : REF_ERROR}`;
}

function shiftCell(p: CellPart, dRow: number, dCol: number): CellPart | null {
  const row = p.absRow ? p.row : p.row + dRow;
  const col = p.absCol ? p.col : p.col + dCol;
  return row < 0 || row > MAX_SHEET_ROW || col < 0 || col > MAX_SHEET_COL ? null : { ...p, row, col };
}

function shiftShape(shape: RefShape, dRow: number, dCol: number): RefShape | null {
  switch (shape.kind) {
    case 'cell': {
      const a = shiftCell(shape.a, dRow, dCol);
      return a && { kind: 'cell', a };
    }
    case 'range': {
      const a = shiftCell(shape.a, dRow, dCol);
      const b = shiftCell(shape.b, dRow, dCol);
      return a && b && { kind: 'range', a, b };
    }
    case 'cols': {
      const move = (p: ColPart) => (p.abs ? p.col : p.col + dCol);
      const [a, b] = [move(shape.a), move(shape.b)];
      return Math.min(a, b) < 0 || Math.max(a, b) > MAX_SHEET_COL ? null : { kind: 'cols', a: { ...shape.a, col: a }, b: { ...shape.b, col: b } };
    }
    case 'rows': {
      const move = (p: RowPart) => (p.abs ? p.row : p.row + dRow);
      const [a, b] = [move(shape.a), move(shape.b)];
      return Math.min(a, b) < 0 || Math.max(a, b) > MAX_SHEET_ROW ? null : { kind: 'rows', a: { ...shape.a, row: a }, b: { ...shape.b, row: b } };
    }
  }
}

/**
 * Moves the relative parts of every reference by (dRow, dCol) like copy / paste, fill-down and sort
 * do: `$` parts stay, string literals and sheet names are untouched. A reference that would leave
 * the sheet becomes `#REF!` (it is never silently clamped onto another cell).
 */
export function shiftFormulaRefs(formula: string, dRow: number, dCol: number): string {
  if (!formula.startsWith('=') || (dRow === 0 && dCol === 0)) return formula;
  return rewriteFormulaRefs(formula, (ref) => {
    const moved = shiftShape(ref.shape, dRow, dCol);
    return moved && formatShape(moved) === formatShape(ref.shape) ? null : withShape(formula, ref, moved);
  });
}
