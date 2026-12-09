import { err } from './formula-functions';
import type { AstNode } from './formula-parser';
import { applyBinary, applyPercent, applyUnary } from './operators';
import { RANGE_MAX_CELLS } from './size-caps';
import type { CellValue } from './workbook-model';

/**
 * Element-wise arithmetic on ranges, the way aggregate functions read it: `SUM(A1:A3*B1:B3)`,
 * `SUMPRODUCT((A1:A9="x")*(B1:B9))`, `SUM(-A1:A3)`. Only operators are lifted over arrays; a
 * function call inside such an expression is evaluated as a single value.
 */
export interface ArrayDeps {
  scalar(node: AstNode): CellValue;
  /** Cell values of a `ref` / `range` node; null when the reference cannot be resolved. */
  matrix(node: AstNode): CellValue[][] | null;
}

function hasRange(node: AstNode): boolean {
  switch (node.kind) {
    case 'range':
      return true;
    case 'unary':
    case 'percent':
      return hasRange(node.expr);
    case 'binary':
      return hasRange(node.left) || hasRange(node.right);
    default:
      return false;
  }
}

/** An operator expression with at least one multi-cell range among its operands. */
export function isArrayExpression(node: AstNode): boolean {
  return (node.kind === 'binary' || node.kind === 'unary' || node.kind === 'percent') && hasRange(node);
}

const width = (m: CellValue[][]): number => m[0]?.length ?? 0;

/** Element of a broadcast operand: a 1-row / 1-column operand repeats, anything else out of range is #N/A. */
function at(m: CellValue[][], row: number, col: number): CellValue {
  const r = m.length === 1 ? 0 : row;
  const c = width(m) === 1 ? 0 : col;
  if (r >= m.length || c >= width(m)) return err('#N/A');
  return m[r][c] ?? null;
}

function combine(op: string, a: CellValue[][], b: CellValue[][]): CellValue[][] | null {
  const rows = a.length === 1 ? b.length : b.length === 1 ? a.length : Math.max(a.length, b.length);
  const cols = width(a) === 1 ? width(b) : width(b) === 1 ? width(a) : Math.max(width(a), width(b));
  if (rows * cols > RANGE_MAX_CELLS) return null;
  const out: CellValue[][] = [];
  for (let r = 0; r < rows; r += 1) {
    const line: CellValue[] = [];
    for (let c = 0; c < cols; c += 1) line.push(applyBinary(op, at(a, r, c), at(b, r, c)));
    out.push(line);
  }
  return out;
}

/** The expression as a matrix; null when an operand range cannot be resolved or the result would be too large. */
export function evalArrayExpression(node: AstNode, deps: ArrayDeps): CellValue[][] | null {
  switch (node.kind) {
    case 'range':
    case 'ref':
      return deps.matrix(node);
    case 'unary': {
      const inner = evalArrayExpression(node.expr, deps);
      return inner && inner.map((line) => line.map((value) => applyUnary(node.op, value)));
    }
    case 'percent': {
      const inner = evalArrayExpression(node.expr, deps);
      return inner && inner.map((line) => line.map(applyPercent));
    }
    case 'binary': {
      const left = evalArrayExpression(node.left, deps);
      const right = left && evalArrayExpression(node.right, deps);
      return left && right && combine(node.op, left, right);
    }
    default:
      return [[deps.scalar(node)]];
  }
}
