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

function compare(op: string, left: CellValue, right: CellValue): boolean {
  const cmp =
    typeof left === 'number' && typeof right === 'number'
      ? left - right
      : toText(left).toLowerCase().localeCompare(toText(right).toLowerCase());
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
