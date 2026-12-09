import {
  MAX_SHEET_COL,
  formatShape,
  MAX_SHEET_ROW,
  rewriteFormulaRefs,
  withShape,
  type CellPart,
  type RefShape,
} from './formula-refs';

/** Inserting or deleting `count` rows / columns starting at the zero-based index `at`. */
export interface StructuralEdit {
  axis: 'row' | 'col';
  kind: 'insert' | 'delete';
  at: number;
  count: number;
}

function limit(edit: StructuralEdit): number {
  return edit.axis === 'row' ? MAX_SHEET_ROW : MAX_SHEET_COL;
}

/** New index of one line (a single cell's row or column); null when that line was deleted. */
export function mapIndex(index: number, edit: StructuralEdit): number | null {
  if (edit.kind === 'insert') {
    const next = index >= edit.at ? index + edit.count : index;
    return next > limit(edit) ? null : next;
  }
  if (index < edit.at) return index;
  return index >= edit.at + edit.count ? index - edit.count : null;
}

/**
 * New `[first, last]` of a span of lines, like a spreadsheet range: an insert inside grows it, an
 * insert above moves it, a delete shrinks it, and a span that lost every line is null.
 */
export function mapSpan(first: number, last: number, edit: StructuralEdit): [number, number] | null {
  const [lo, hi] = first <= last ? [first, last] : [last, first];
  if (edit.kind === 'insert') {
    const start = lo >= edit.at ? lo + edit.count : lo;
    const end = hi >= edit.at ? hi + edit.count : hi;
    return end > limit(edit) ? null : [start, end];
  }
  const lastDeleted = edit.at + edit.count - 1;
  if (lo >= edit.at && hi <= lastDeleted) return null;
  const start = lo > lastDeleted ? lo - edit.count : lo >= edit.at ? edit.at : lo;
  const end = hi > lastDeleted ? hi - edit.count : hi >= edit.at ? edit.at - 1 : hi;
  return start <= end ? [start, end] : null;
}

function mapCellPair(a: CellPart, b: CellPart, edit: StructuralEdit): { a: CellPart; b: CellPart } | null {
  if (edit.axis === 'row') {
    const span = mapSpan(a.row, b.row, edit);
    if (!span) return null;
    const [first, second] = a.row <= b.row ? [a, b] : [b, a];
    return { a: { ...first, row: span[0] }, b: { ...second, row: span[1] } };
  }
  const span = mapSpan(a.col, b.col, edit);
  if (!span) return null;
  const [first, second] = a.col <= b.col ? [a, b] : [b, a];
  return { a: { ...first, col: span[0] }, b: { ...second, col: span[1] } };
}

/** The reference after the edit; null = #REF!. Whole-column refs ignore row edits and the reverse. */
export function adjustShape(shape: RefShape, edit: StructuralEdit): RefShape | null {
  switch (shape.kind) {
    case 'cell': {
      const index = mapIndex(edit.axis === 'row' ? shape.a.row : shape.a.col, edit);
      if (index === null) return null;
      return { kind: 'cell', a: edit.axis === 'row' ? { ...shape.a, row: index } : { ...shape.a, col: index } };
    }
    case 'range': {
      const pair = mapCellPair(shape.a, shape.b, edit);
      return pair && { kind: 'range', ...pair };
    }
    case 'cols': {
      if (edit.axis !== 'col') return shape;
      const span = mapSpan(shape.a.col, shape.b.col, edit);
      const [first, second] = shape.a.col <= shape.b.col ? [shape.a, shape.b] : [shape.b, shape.a];
      return span && { kind: 'cols', a: { ...first, col: span[0] }, b: { ...second, col: span[1] } };
    }
    case 'rows': {
      if (edit.axis !== 'row') return shape;
      const span = mapSpan(shape.a.row, shape.b.row, edit);
      const [first, second] = shape.a.row <= shape.b.row ? [shape.a, shape.b] : [shape.b, shape.a];
      return span && { kind: 'rows', a: { ...first, row: span[0] }, b: { ...second, row: span[1] } };
    }
  }
}

function sameName(a: string, b: string): boolean {
  return a.trim().toLowerCase() === b.trim().toLowerCase();
}

/**
 * Rewrites a formula that lives on `ownerSheet` after rows / columns were inserted into or deleted
 * from `editedSheet`: every reference that points at the edited sheet (unqualified ones count when
 * the formula sits on that sheet) moves, grows, shrinks or becomes `#REF!`.
 */
export function applyStructuralEditToFormula(
  formula: string,
  ownerSheet: string,
  editedSheet: string,
  edit: StructuralEdit,
): string {
  if (!formula.startsWith('=')) return formula;
  return rewriteFormulaRefs(formula, (ref) => {
    if (!sameName(ref.sheet ?? ownerSheet, editedSheet)) return null;
    const next = adjustShape(ref.shape, edit);
    return next && formatShape(next) === formatShape(ref.shape) ? null : withShape(formula, ref, next);
  });
}
