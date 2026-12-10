import { err, toNumber, toText } from './formula-functions';
import { isCellError, type CellValue } from './workbook-model';

/** The operators of the formula grammar applied to already evaluated values (scalar and per array element). */
const COMPARISONS = new Set(['=', '<>', '<', '<=', '>', '>=']);

export function applyUnary(op: '+' | '-', value: CellValue): CellValue {
  if (isCellError(value)) return value;
  const n = toNumber(value);
  if (n === null) return err('#VALUE!');
  return op === '-' ? -n : n;
}

export function applyPercent(value: CellValue): CellValue {
  if (isCellError(value)) return value;
  const n = toNumber(value);
  return n === null ? err('#VALUE!') : n / 100;
}

type Comparable = number | string | boolean;

const TYPE_RANK: Record<'number' | 'string' | 'boolean', number> = { number: 0, string: 1, boolean: 2 };

function blankAs(other: CellValue): Comparable {
  if (typeof other === 'string') return '';
  if (typeof other === 'boolean') return false;
  return 0;
}

function comparable(value: CellValue, other: CellValue): Comparable {
  if (value === null) return blankAs(other);
  if (typeof value === 'number' || typeof value === 'string' || typeof value === 'boolean') return value;
  return toText(value);
}

function orderOf(left: Comparable, right: Comparable): number {
  const leftType = typeof left as keyof typeof TYPE_RANK;
  const rightType = typeof right as keyof typeof TYPE_RANK;
  if (leftType !== rightType) return TYPE_RANK[leftType] - TYPE_RANK[rightType];
  if (leftType === 'string') return (left as string).toLowerCase().localeCompare((right as string).toLowerCase());
  return Number(left) - Number(right);
}

function compare(op: string, left: CellValue, right: CellValue): boolean {
  const cmp = orderOf(comparable(left, right), comparable(right, left));
  if (op === '=') return cmp === 0;
  if (op === '<>') return cmp !== 0;
  if (op === '<') return cmp < 0;
  if (op === '<=') return cmp <= 0;
  if (op === '>') return cmp > 0;
  return cmp >= 0;
}

export function applyBinary(op: string, left: CellValue, right: CellValue): CellValue {
  if (isCellError(left)) return left;
  if (isCellError(right)) return right;
  if (op === '&') return `${toText(left)}${toText(right)}`;
  if (COMPARISONS.has(op)) return compare(op, left, right);
  const a = toNumber(left);
  const b = toNumber(right);
  if (a === null || b === null) return err('#VALUE!');
  if (op === '+') return a + b;
  if (op === '-') return a - b;
  if (op === '*') return a * b;
  if (op === '/') return b === 0 ? err('#DIV/0!') : a / b;
  if (op === '^') return a ** b;
  return err('#VALUE!');
}
