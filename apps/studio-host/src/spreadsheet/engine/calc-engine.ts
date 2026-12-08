import { normalizeRange, parseCellRef, type RangeCoord } from './cell-ref';
import { err, evalFunction, toNumber, toText, type EvalContext } from './formula-functions';
import { parseFormulaAst, type AstNode } from './formula-parser';
import { parseUserInput } from './number-format';
import {
  cellKey,
  getCell,
  isCellError,
  parseCellKey,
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

export function recalculateWorkbook(wb: Workbook): void {
  const cache = new Map<string, CellValue>();
  const visiting = new Set<string>();
  const astCache = new Map<string, AstNode>();

  const findSheetIndex = (name: string | undefined, fallbackIdx: number): number => {
    if (!name) return fallbackIdx;
    const clean = name.trim().toLowerCase();
    const found = wb.sheets.findIndex((s) => s.name.toLowerCase() === clean);
    return found;
  };

  const evaluateCell = (sheetIdx: number, row: number, col: number): CellValue => {
    if (sheetIdx < 0 || sheetIdx >= wb.sheets.length) return err('#REF!');
    const fullKey = `${sheetIdx}:${row}:${col}`;
    if (cache.has(fullKey)) return cache.get(fullKey) ?? null;
    if (visiting.has(fullKey)) return err('#CIRC!');

    const sheet = wb.sheets[sheetIdx];
    const cell = getCell(sheet, row, col);
    if (!cell) return null;

    if (!cell.raw.startsWith('=')) {
      const val = cell.raw === '' ? null : cell.value ?? parseUserInput(cell.raw).value;
      cell.value = val;
      cache.set(fullKey, val);
      return val;
    }

    visiting.add(fullKey);
    let ast = astCache.get(cell.raw);
    if (!ast) {
      ast = parseFormulaAst(cell.raw);
      astCache.set(cell.raw, ast);
    }

    const resolveRangeDims = (
      node: AstNode,
    ): { sheetIdx: number; range: RangeCoord } | null => {
      if (node.kind === 'ref') {
        const idx = findSheetIndex(node.sheet, sheetIdx);
        const coord = parseCellRef(node.ref);
        if (idx < 0 || !coord) return null;
        return {
          sheetIdx: idx,
          range: { startRow: coord.row, startCol: coord.col, endRow: coord.row, endCol: coord.col },
        };
      }
      if (node.kind === 'range') {
        const idx = findSheetIndex(node.sheet, sheetIdx);
        const left = parseCellRef(node.start);
        const right = parseCellRef(node.end);
        if (idx < 0 || !left || !right) return null;
        return { sheetIdx: idx, range: normalizeRange(left, right) };
      }
      return null;
    };

    const evalNode = (node: AstNode): CellValue => {
      switch (node.kind) {
        case 'number':
          return node.value;
        case 'string':
          return node.value;
        case 'boolean':
          return node.value;
        case 'error':
          return { error: node.value as CellErrorCode };
        case 'ref': {
          const dims = resolveRangeDims(node);
          if (!dims) return err('#REF!');
          return evaluateCell(dims.sheetIdx, dims.range.startRow, dims.range.startCol);
        }
        case 'range':
          return err('#VALUE!');
        case 'unary': {
          const inner = evalNode(node.expr);
          if (isCellError(inner)) return inner;
          const n = toNumber(inner);
          if (n === null) return err('#VALUE!');
          return node.op === '-' ? -n : n;
        }
        case 'percent': {
          const inner = evalNode(node.expr);
          if (isCellError(inner)) return inner;
          const n = toNumber(inner);
          return n === null ? err('#VALUE!') : n / 100;
        }
        case 'binary': {
          const left = evalNode(node.left);
          if (isCellError(left)) return left;
          const right = evalNode(node.right);
          if (isCellError(right)) return right;

          if (node.op === '&') return `${toText(left)}${toText(right)}`;
          if (['=', '<>', '<', '<=', '>', '>='].includes(node.op)) {
            const cmp =
              typeof left === 'number' && typeof right === 'number'
                ? left - right
                : toText(left).toLowerCase().localeCompare(toText(right).toLowerCase());
            if (node.op === '=') return cmp === 0;
            if (node.op === '<>') return cmp !== 0;
            if (node.op === '<') return cmp < 0;
            if (node.op === '<=') return cmp <= 0;
            if (node.op === '>') return cmp > 0;
            return cmp >= 0;
          }

          const a = toNumber(left);
          const b = toNumber(right);
          if (a === null || b === null) return err('#VALUE!');
          if (node.op === '+') return a + b;
          if (node.op === '-') return a - b;
          if (node.op === '*') return a * b;
          if (node.op === '/') return b === 0 ? err('#DIV/0!') : a / b;
          if (node.op === '^') return a ** b;
          return err('#VALUE!');
        }
        case 'call':
          return evalFunction(node.name, node.args, ctx);
      }
    };

    const ctx: EvalContext = {
      currentRow: row,
      currentCol: col,
      evalNode,
      resolveRangeMatrix: (node) => {
        const dims = resolveRangeDims(node);
        if (!dims) return null;
        const rows = Math.min(2000, dims.range.endRow - dims.range.startRow + 1);
        const cols = Math.min(200, dims.range.endCol - dims.range.startCol + 1);
        const out: CellValue[][] = [];
        for (let dr = 0; dr < rows; dr += 1) {
          const line: CellValue[] = [];
          for (let dc = 0; dc < cols; dc += 1) {
            line.push(evaluateCell(dims.sheetIdx, dims.range.startRow + dr, dims.range.startCol + dc));
          }
          out.push(line);
        }
        return out;
      },
      getRangeDims: (node) => {
        const dims = resolveRangeDims(node);
        if (!dims) return null;
        return {
          startRow: dims.range.startRow,
          startCol: dims.range.startCol,
          rows: dims.range.endRow - dims.range.startRow + 1,
          cols: dims.range.endCol - dims.range.startCol + 1,
        };
      },
    };

    const result = evalNode(ast);
    visiting.delete(fullKey);
    cell.value = result;
    cache.set(fullKey, result);
    return result;
  };

  for (let s = 0; s < wb.sheets.length; s += 1) {
    const sheet = wb.sheets[s];
    for (const key of Object.keys(sheet.cells)) {
      const pos = parseCellKey(key);
      if (pos) evaluateCell(s, pos.row, pos.col);
    }
  }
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
