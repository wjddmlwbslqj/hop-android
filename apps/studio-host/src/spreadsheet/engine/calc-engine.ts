import { normalizeRange, type RangeCoord } from './cell-ref';
import { evalArrayExpression, isArrayExpression } from './array-eval';
import { err, evalFunction, type EvalContext } from './formula-functions';
import { parseFormulaAst, type AstNode } from './formula-parser';
import { applyBinary, applyPercent, applyUnary } from './operators';
import { readableRange, resolveReferenceNode, type ResolvedRef, type SheetFinder, type UsedEnd } from './range-resolve';
import { parseUserInput } from './number-format';
import {
  cellKey,
  getCell,
  isCellError,
  parseCellKey,
  type CellData,
  type CellErrorCode,
  type CellValue,
  type Workbook,
  type Worksheet,
} from './workbook-model';

export interface SelectionStats {
  count: number;
  numCount: number;
  sum: number;
  avg: number;
  min: number | null;
  max: number | null;
}

function usedEndOf(sheet: Worksheet): UsedEnd | null {
  let endRow = -1;
  let endCol = -1;
  for (const key of Object.keys(sheet.cells)) {
    const pos = parseCellKey(key);
    if (!pos) continue;
    if (pos.row > endRow) endRow = pos.row;
    if (pos.col > endCol) endCol = pos.col;
  }
  return endRow < 0 ? null : { endRow, endCol };
}

const AST_CACHE_LIMIT = 4096;
const astCache = new Map<string, AstNode>();

function parsedFormula(raw: string): AstNode {
  const cached = astCache.get(raw);
  if (cached) return cached;
  const ast = parseFormulaAst(raw);
  if (astCache.size >= AST_CACHE_LIMIT) astCache.delete(astCache.keys().next().value as string);
  astCache.set(raw, ast);
  return ast;
}

export function recalculateWorkbook(wb: Workbook): void {
  const cache = new Map<string, CellValue>();
  const visiting = new Set<string>();
  /** Materialized ranges of this pass: `=SUMIF($A:$A, ...)` repeated in a column reads the column once. */
  const matrixCache = new Map<string, CellValue[][]>();
  const usedCache = new Map<number, UsedEnd | null>();

  const findSheetIndex: SheetFinder = (name, fallbackIdx) => {
    if (!name) return fallbackIdx;
    const clean = name.trim().toLowerCase();
    return wb.sheets.findIndex((s) => s.name.toLowerCase() === clean);
  };

  const usedEnd = (sheetIdx: number): UsedEnd | null => {
    if (!usedCache.has(sheetIdx)) usedCache.set(sheetIdx, usedEndOf(wb.sheets[sheetIdx]));
    return usedCache.get(sheetIdx) ?? null;
  };

  const readMatrix = (ref: ResolvedRef): CellValue[][] | null => {
    const range = readableRange(ref, usedEnd(ref.sheetIdx));
    if (!range) return null;
    const key = `${ref.sheetIdx}|${range.startRow}:${range.startCol}:${range.endRow}:${range.endCol}`;
    const hit = matrixCache.get(key);
    if (hit) return hit;
    const sheet = wb.sheets[ref.sheetIdx];
    const out: CellValue[][] = [];
    for (let r = range.startRow; r <= range.endRow; r += 1) {
      const line: CellValue[] = [];
      for (let c = range.startCol; c <= range.endCol; c += 1) {
        line.push(sheet.cells[cellKey(r, c)] ? evaluateCell(ref.sheetIdx, r, c) : null);
      }
      out.push(line);
    }
    matrixCache.set(key, out);
    return out;
  };

  function evaluateCell(sheetIdx: number, row: number, col: number): CellValue {
    if (sheetIdx < 0 || sheetIdx >= wb.sheets.length) return err('#REF!');
    const sheet = wb.sheets[sheetIdx];
    const cell = getCell(sheet, row, col);
    if (!cell) return null;
    // Constants are settled without the per-pass cache: re-reading one is as cheap as a cache hit, and
    // skipping the key/Map traffic is what keeps a 250k-cell sheet from costing hundreds of ms per edit.
    if (!cell.raw.startsWith('=')) return settleConstant(cell);

    const fullKey = `${sheetIdx}:${row}:${col}`;
    if (cache.has(fullKey)) return cache.get(fullKey) ?? null;
    if (visiting.has(fullKey)) return err('#CIRC!');

    visiting.add(fullKey);
    const ast = parsedFormula(cell.raw);

    const referenceOf = (node: AstNode) => resolveReferenceNode(node, sheetIdx, findSheetIndex);
    const matrixOf = (node: AstNode): CellValue[][] | null => {
      const ref = referenceOf(node);
      return ref ? readMatrix(ref) : null;
    };

    const evalNode = (node: AstNode): CellValue => {
      switch (node.kind) {
        case 'number':
        case 'string':
        case 'boolean':
          return node.value;
        case 'error':
          return { error: node.value as CellErrorCode };
        case 'ref': {
          const ref = referenceOf(node);
          return ref ? evaluateCell(ref.sheetIdx, ref.range.startRow, ref.range.startCol) : err('#REF!');
        }
        case 'range':
          // A range as a plain value (outside an aggregate) has no single value.
          return referenceOf(node) ? err('#VALUE!') : err('#REF!');
        case 'unary': {
          return applyUnary(node.op, evalNode(node.expr));
        }
        case 'percent':
          return applyPercent(evalNode(node.expr));
        case 'binary': {
          const left = evalNode(node.left);
          if (isCellError(left)) return left;
          return applyBinary(node.op, left, evalNode(node.right));
        }
        case 'call':
          return evalFunction(node.name, node.args, ctx);
      }
    };

    const ctx: EvalContext = {
      currentRow: row,
      currentCol: col,
      evalNode,
      resolveRangeMatrix: (node) =>
        isArrayExpression(node) ? evalArrayExpression(node, { scalar: evalNode, matrix: matrixOf }) : matrixOf(node),
      getRangeDims: (node) => {
        const ref = referenceOf(node);
        if (!ref) return null;
        const { startRow, startCol, endRow, endCol } = ref.range;
        return { startRow, startCol, rows: endRow - startRow + 1, cols: endCol - startCol + 1 };
      },
    };

    const result = evalNode(ast);
    visiting.delete(fullKey);
    cell.value = result;
    cache.set(fullKey, result);
    return result;
  }

  for (let s = 0; s < wb.sheets.length; s += 1) {
    const sheet = wb.sheets[s];
    for (const key of Object.keys(sheet.cells)) {
      const cell = sheet.cells[key];
      if (!cell.raw.startsWith('=')) {
        settleConstant(cell);
        continue;
      }
      const pos = parseCellKey(key);
      if (pos) evaluateCell(s, pos.row, pos.col);
    }
  }
}

function settleConstant(cell: CellData): CellValue {
  const val = cell.raw === '' ? null : cell.value ?? parseUserInput(cell.raw).value;
  cell.value = val;
  return val;
}

export function summarizeSelection(sheet: Worksheet, range: RangeCoord): SelectionStats {
  const norm = normalizeRange({ row: range.startRow, col: range.startCol }, { row: range.endRow, col: range.endCol });
  let count = 0;
  let numCount = 0;
  let sum = 0;
  let min: number | null = null;
  let max: number | null = null;

  for (let r = norm.startRow; r <= norm.endRow; r += 1) {
    for (let c = norm.startCol; c <= norm.endCol; c += 1) {
      const cell = getCell(sheet, r, c);
      if (!cell || cell.value === null || cell.value === '') continue;
      count += 1;
      if (typeof cell.value === 'number' && Number.isFinite(cell.value)) {
        numCount += 1;
        sum += cell.value;
        min = min === null ? cell.value : Math.min(min, cell.value);
        max = max === null ? cell.value : Math.max(max, cell.value);
      }
    }
  }

  return {
    count,
    numCount,
    sum,
    avg: numCount > 0 ? sum / numCount : 0,
    min,
    max,
  };
}
