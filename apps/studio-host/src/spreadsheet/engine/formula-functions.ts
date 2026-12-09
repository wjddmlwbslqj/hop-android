import type { AstNode } from './formula-parser';
import { dateToExcelSerial, excelSerialToDate, formatCellValue } from './number-format';
import { roundDecimal } from './rounding';
import { hasWildcardSyntax, wildcardMatches } from './wildcard-match';
import { isCellError, type CellErrorCode, type CellValue } from './workbook-model';

export interface FunctionMeta {
  name: string;
  signature: string;
  descKo: string;
  descEn: string;
}

export const FUNCTION_CATALOG: readonly FunctionMeta[] = [
  { name: 'SUM', signature: 'SUM(num1, [num2], ...)', descKo: '범위 합계를 구합니다.', descEn: 'Adds values in cells or ranges.' },
  { name: 'AVERAGE', signature: 'AVERAGE(num1, [num2], ...)', descKo: '평균값을 계산합니다.', descEn: 'Calculates the arithmetic mean.' },
  { name: 'COUNT', signature: 'COUNT(val1, [val2], ...)', descKo: '숫자 셀의 개수를 셉니다.', descEn: 'Counts numeric cells.' },
  { name: 'COUNTA', signature: 'COUNTA(val1, [val2], ...)', descKo: '비어 있지 않은 셀의 개수를 셉니다.', descEn: 'Counts non-empty cells.' },
  { name: 'COUNTBLANK', signature: 'COUNTBLANK(range)', descKo: '빈 셀 개수를 셉니다.', descEn: 'Counts empty cells in a range.' },
  { name: 'MIN', signature: 'MIN(num1, [num2], ...)', descKo: '최솟값을 반환합니다.', descEn: 'Returns the smallest value.' },
  { name: 'MAX', signature: 'MAX(num1, [num2], ...)', descKo: '최댓값을 반환합니다.', descEn: 'Returns the largest value.' },
  { name: 'MEDIAN', signature: 'MEDIAN(num1, ...)', descKo: '중앙값을 구합니다.', descEn: 'Returns the median number.' },
  { name: 'STDEV', signature: 'STDEV(num1, ...)', descKo: '표본 표준편차를 구합니다.', descEn: 'Sample standard deviation.' },
  { name: 'LARGE', signature: 'LARGE(range, k)', descKo: 'k번째로 큰 값을 반환합니다.', descEn: 'Returns the k-th largest value.' },
  { name: 'SMALL', signature: 'SMALL(range, k)', descKo: 'k번째로 작은 값을 반환합니다.', descEn: 'Returns the k-th smallest value.' },
  { name: 'RANK', signature: 'RANK(num, ref, [order])', descKo: '범위 내 순위를 구합니다.', descEn: 'Returns rank in a list.' },
  { name: 'IF', signature: 'IF(cond, true_val, [false_val])', descKo: '조건에 따라 값을 분기합니다.', descEn: 'Conditional branch.' },
  { name: 'IFS', signature: 'IFS(cond1, val1, ...)', descKo: '다중 조건 분기를 수행합니다.', descEn: 'Evaluates multiple conditions.' },
  { name: 'IFERROR', signature: 'IFERROR(val, fallback)', descKo: '오류 시 대체 값을 반환합니다.', descEn: 'Returns fallback if error.' },
  { name: 'IFNA', signature: 'IFNA(val, fallback)', descKo: '#N/A 오류 시 대체 값을 반환합니다.', descEn: 'Returns fallback if #N/A.' },
  { name: 'AND', signature: 'AND(cond1, ...)', descKo: '모두 참이면 TRUE를 반환합니다.', descEn: 'TRUE if all conditions pass.' },
  { name: 'OR', signature: 'OR(cond1, ...)', descKo: '하나라도 참이면 TRUE를 반환합니다.', descEn: 'TRUE if any condition passes.' },
  { name: 'NOT', signature: 'NOT(cond)', descKo: '논리 값을 반전합니다.', descEn: 'Reverses a boolean value.' },
  { name: 'XOR', signature: 'XOR(cond1, ...)', descKo: '배타적 논리합을 계산합니다.', descEn: 'Exclusive OR.' },
  { name: 'SWITCH', signature: 'SWITCH(expr, k1, v1, ..., [def])', descKo: '값 목록에 따라 결과를 선택합니다.', descEn: 'Matches expression against cases.' },
  { name: 'SUMIF', signature: 'SUMIF(range, criteria, [sum_range])', descKo: '조건에 맞는 셀의 합계를 구합니다.', descEn: 'Conditional sum.' },
  { name: 'SUMIFS', signature: 'SUMIFS(sum_range, r1, c1, ...)', descKo: '복수 조건 합계를 구합니다.', descEn: 'Multi-criteria sum.' },
  { name: 'SUMPRODUCT', signature: 'SUMPRODUCT(arr1, [arr2], ...)', descKo: '대응 원소를 곱해 합산합니다.', descEn: 'Sum of products.' },
  { name: 'COUNTIF', signature: 'COUNTIF(range, criteria)', descKo: '조건에 맞는 셀 개수를 셉니다.', descEn: 'Conditional count.' },
  { name: 'COUNTIFS', signature: 'COUNTIFS(r1, c1, ...)', descKo: '복수 조건 개수를 셉니다.', descEn: 'Multi-criteria count.' },
  { name: 'AVERAGEIF', signature: 'AVERAGEIF(range, criteria, [avg_range])', descKo: '조건에 맞는 평균을 구합니다.', descEn: 'Conditional average.' },
  { name: 'AVERAGEIFS', signature: 'AVERAGEIFS(avg_range, r1, c1, ...)', descKo: '복수 조건 평균을 구합니다.', descEn: 'Multi-criteria average.' },
  { name: 'VLOOKUP', signature: 'VLOOKUP(key, table, col, [approx])', descKo: '첫 열에서 찾아 지정 열 값을 반환합니다.', descEn: 'Vertical table lookup.' },
  { name: 'HLOOKUP', signature: 'HLOOKUP(key, table, row, [approx])', descKo: '첫 행에서 찾아 지정 행 값을 반환합니다.', descEn: 'Horizontal table lookup.' },
  { name: 'XLOOKUP', signature: 'XLOOKUP(key, lookup, return, [not_found])', descKo: '유연한 양방향 검색을 수행합니다.', descEn: 'Modern lookup in any column.' },
  { name: 'INDEX', signature: 'INDEX(range, row, [col])', descKo: '행/열 위치의 값을 반환합니다.', descEn: 'Returns value by row and column.' },
  { name: 'MATCH', signature: 'MATCH(key, range, [type])', descKo: '일치하는 항목의 상대 위치를 반환합니다.', descEn: 'Finds relative position.' },
  { name: 'ROUND', signature: 'ROUND(num, digits)', descKo: '지정 자릿수로 반올림합니다.', descEn: 'Rounds to N digits.' },
  { name: 'ROUNDUP', signature: 'ROUNDUP(num, digits)', descKo: '올림합니다.', descEn: 'Rounds away from zero.' },
  { name: 'ROUNDDOWN', signature: 'ROUNDDOWN(num, digits)', descKo: '버림합니다.', descEn: 'Rounds toward zero.' },
  { name: 'ABS', signature: 'ABS(num)', descKo: '절댓값을 구합니다.', descEn: 'Absolute value.' },
  { name: 'CONCAT', signature: 'CONCAT(text1, ...)', descKo: '문자열을 하나로 잇습니다.', descEn: 'Joins text strings.' },
  { name: 'TEXTJOIN', signature: 'TEXTJOIN(delim, ignore_empty, ...)', descKo: '구분자로 문자열을 결합합니다.', descEn: 'Joins text with delimiter.' },
  { name: 'LEFT', signature: 'LEFT(text, [num])', descKo: '왼쪽에서 글자를 추출합니다.', descEn: 'Extracts leftmost characters.' },
  { name: 'RIGHT', signature: 'RIGHT(text, [num])', descKo: '오른쪽에서 글자를 추출합니다.', descEn: 'Extracts rightmost characters.' },
  { name: 'MID', signature: 'MID(text, start, count)', descKo: '중간 문자열을 추출합니다.', descEn: 'Extracts middle characters.' },
  { name: 'LEN', signature: 'LEN(text)', descKo: '문자 길이를 구합니다.', descEn: 'Length of text.' },
  { name: 'TRIM', signature: 'TRIM(text)', descKo: '앞뒤 및 중복 공백을 정리합니다.', descEn: 'Trims extra spaces.' },
  { name: 'TODAY', signature: 'TODAY()', descKo: '오늘 날짜 일련번호를 반환합니다.', descEn: 'Current date serial.' },
  { name: 'NOW', signature: 'NOW()', descKo: '현재 날짜 및 시각을 반환합니다.', descEn: 'Current date and time.' },
  { name: 'DATE', signature: 'DATE(year, month, day)', descKo: '연·월·일로 날짜를 만듭니다.', descEn: 'Constructs a date.' },
  { name: 'TEXT', signature: 'TEXT(val, format_text)', descKo: '서식을 적용한 문자열로 변환합니다.', descEn: 'Formats value as text.' },
  { name: 'SUBTOTAL', signature: 'SUBTOTAL(func_num, ref, ...)', descKo: '부분합 함수를 계산합니다.', descEn: 'Calculates subtotal.' },
];

export interface EvalContext {
  currentRow: number;
  currentCol: number;
  evalNode: (node: AstNode) => CellValue;
  resolveRangeMatrix: (node: AstNode) => CellValue[][] | null;
  getRangeDims: (node: AstNode) => { startRow: number; startCol: number; rows: number; cols: number } | null;
}

export const err = (code: CellErrorCode): CellValue => ({ error: code });

export function toNumber(val: CellValue): number | null {
  if (val === null || val === '') return 0;
  if (typeof val === 'number') return Number.isFinite(val) ? val : null;
  if (typeof val === 'boolean') return val ? 1 : 0;
  if (typeof val === 'string') {
    const t = val.trim();
    if (!t) return 0;
    const n = Number(t.replace(/,/g, ''));
    return Number.isFinite(n) ? n : null;
  }
  return null;
}

export function toStrictNumber(val: CellValue): number | null {
  if (typeof val === 'number') return Number.isFinite(val) ? val : null;
  if (typeof val === 'boolean') return val ? 1 : 0;
  if (typeof val === 'string' && val.trim() !== '') {
    const n = Number(val.trim().replace(/,/g, ''));
    return Number.isFinite(n) ? n : null;
  }
  return null;
}

export function toBool(val: CellValue): boolean | null {
  if (typeof val === 'boolean') return val;
  if (typeof val === 'number') return val !== 0;
  if (val === null) return false;
  if (typeof val === 'string') {
    const u = val.trim().toUpperCase();
    if (u === 'TRUE') return true;
    if (u === 'FALSE') return false;
  }
  return null;
}

export function toText(val: CellValue): string {
  if (val === null || val === undefined) return '';
  if (isCellError(val)) return val.error;
  if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
  return String(val);
}

/**
 * Cells of a range reference that are missing from its matrix because a whole column / row or a
 * huge range is read only up to the used area. They are all blank, so blank-counting functions add them back.
 */
function blankPadding(arg: AstNode, mat: CellValue[][], ctx: EvalContext): number {
  const dims = ctx.getRangeDims(arg);
  if (!dims) return 0;
  return Math.max(0, dims.rows * dims.cols - mat.length * (mat[0]?.length ?? 0));
}

function collectArgValues(args: AstNode[], ctx: EvalContext): CellValue[] {
  const out: CellValue[] = [];
  for (const arg of args) {
    const matrix = ctx.resolveRangeMatrix(arg);
    if (matrix) {
      for (const row of matrix) out.push(...row);
    } else {
      out.push(ctx.evalNode(arg));
    }
  }
  return out;
}

function collectStrictNumbers(args: AstNode[], ctx: EvalContext): number[] | CellValue {
  const nums: number[] = [];
  for (const arg of args) {
    const matrix = ctx.resolveRangeMatrix(arg);
    if (matrix) {
      for (const row of matrix) {
        for (const v of row) {
          if (isCellError(v)) return v;
          if (typeof v === 'number' && Number.isFinite(v)) nums.push(v);
        }
      }
    } else {
      const v = ctx.evalNode(arg);
      if (isCellError(v)) return v;
      if (v === null || v === '') continue;
      const n = toStrictNumber(v);
      if (n === null) return err('#VALUE!');
      nums.push(n);
    }
  }
  return nums;
}

export function matchesCriteria(cellVal: CellValue, criteriaVal: CellValue): boolean {
  if (isCellError(criteriaVal)) return isCellError(cellVal) && cellVal.error === criteriaVal.error;
  const critStr = toText(criteriaVal);
  const opMatch = /^(>=|<=|<>|>|<|=)(.*)$/.exec(critStr);
  if (opMatch) {
    const op = opMatch[1];
    const rhsRaw = opMatch[2];
    const rhsNum = rhsRaw.trim() !== '' ? Number(rhsRaw.replace(/,/g, '')) : Number.NaN;
    const lhsNum = typeof cellVal === 'number' ? cellVal : Number.NaN;
    if (op !== '=' && op !== '<>' && (Number.isNaN(lhsNum) || Number.isNaN(rhsNum))) {
      if (typeof cellVal === 'string') {
        const l = cellVal.toLowerCase();
        const r = rhsRaw.toLowerCase();
        if (op === '>') return l > r;
        if (op === '<') return l < r;
        if (op === '>=') return l >= r;
        if (op === '<=') return l <= r;
      }
      return false;
    }
    if (!Number.isNaN(lhsNum) && !Number.isNaN(rhsNum)) {
      if (op === '=') return lhsNum === rhsNum;
      if (op === '<>') return lhsNum !== rhsNum;
      if (op === '>') return lhsNum > rhsNum;
      if (op === '>=') return lhsNum >= rhsNum;
      if (op === '<') return lhsNum < rhsNum;
      if (op === '<=') return lhsNum <= rhsNum;
    }
    const lhsText = toText(cellVal).toLowerCase();
    const rhsText = rhsRaw.toLowerCase();
    const textEqual = hasWildcardSyntax(rhsRaw) ? wildcardMatches(rhsRaw, lhsText) : lhsText === rhsText;
    if (op === '=') return textEqual;
    if (op === '<>') return !textEqual;
  }

  if (typeof criteriaVal === 'number' && typeof cellVal === 'number') return cellVal === criteriaVal;
  if (typeof criteriaVal === 'boolean' && typeof cellVal === 'boolean') return cellVal === criteriaVal;
  const lhsText = toText(cellVal);
  if (hasWildcardSyntax(critStr)) return wildcardMatches(critStr, lhsText);
  return lhsText.toLowerCase() === critStr.toLowerCase();
}

function compareLookupValues(a: CellValue, b: CellValue): number {
  if (typeof a === 'number' && typeof b === 'number') return a - b;
  return toText(a).toLowerCase().localeCompare(toText(b).toLowerCase());
}

function evalCriteriaAggregate(
  mode: 'sum' | 'avg' | 'count',
  args: AstNode[],
  ctx: EvalContext,
  multi: boolean,
): CellValue {
  if ((!multi && args.length < 2) || (multi && args.length < (mode === 'count' ? 2 : 3))) {
    return err('#VALUE!');
  }
  let targetMatrix: CellValue[][] | null = null;
  let pairStart = 0;

  if (multi) {
    if (mode !== 'count') {
      targetMatrix = ctx.resolveRangeMatrix(args[0]);
      if (!targetMatrix) return err('#VALUE!');
      pairStart = 1;
    }
  } else {
    const condMat = ctx.resolveRangeMatrix(args[0]);
    if (!condMat) return err('#VALUE!');
    targetMatrix = args[2] ? ctx.resolveRangeMatrix(args[2]) : condMat;
    if (!targetMatrix) return err('#VALUE!');
    const crit = ctx.evalNode(args[1]);
    let sum = 0;
    let cnt = 0;
    for (let r = 0; r < condMat.length; r += 1) {
      for (let c = 0; c < condMat[r].length; c += 1) {
        if (!matchesCriteria(condMat[r][c], crit)) continue;
        const val = targetMatrix[r]?.[c] ?? null;
        if (mode === 'count') cnt += 1;
        else if (typeof val === 'number' && Number.isFinite(val)) {
          sum += val;
          cnt += 1;
        }
      }
    }
    // Cells of the range that were cut off (beyond the used area) are blank and count when blanks match.
    if (mode === 'count') return cnt + (matchesCriteria(null, crit) ? blankPadding(args[0], condMat, ctx) : 0);
    if (mode === 'avg') return cnt === 0 ? err('#DIV/0!') : sum / cnt;
    return sum;
  }

  const pairs: Array<{ mat: CellValue[][]; crit: CellValue }> = [];
  for (let i = pairStart; i + 1 < args.length; i += 2) {
    const mat = ctx.resolveRangeMatrix(args[i]);
    if (!mat) return err('#VALUE!');
    pairs.push({ mat, crit: ctx.evalNode(args[i + 1]) });
  }
  const baseRows = pairs[0].mat.length;
  const baseCols = pairs[0].mat[0]?.length ?? 0;
  let sum = 0;
  let cnt = 0;
  for (let r = 0; r < baseRows; r += 1) {
    for (let c = 0; c < baseCols; c += 1) {
      if (!pairs.every((p) => matchesCriteria(p.mat[r]?.[c] ?? null, p.crit))) continue;
      if (mode === 'count') {
        cnt += 1;
      } else {
        const val = targetMatrix?.[r]?.[c] ?? null;
        if (typeof val === 'number' && Number.isFinite(val)) {
          sum += val;
          cnt += 1;
        }
      }
    }
  }
  if (mode === 'count') {
    const padded = pairs.every((p) => matchesCriteria(null, p.crit)) ? blankPadding(args[pairStart], pairs[0].mat, ctx) : 0;
    return cnt + padded;
  }
  if (mode === 'avg') return cnt === 0 ? err('#DIV/0!') : sum / cnt;
  return sum;
}


export function evalFunction(rawName: string, args: AstNode[], ctx: EvalContext): CellValue {
  const name = rawName.toUpperCase();

  switch (name) {
    case 'TRUE':
      return true;
    case 'FALSE':
      return false;
    case 'PI':
      return Math.PI;
    case 'RAND':
      return Math.random();
    case 'TODAY':
      return dateToExcelSerial(new Date());
    case 'NOW': {
      const now = new Date();
      return (
        dateToExcelSerial(now) +
        (now.getHours() * 3600 + now.getMinutes() * 60 + now.getSeconds()) / 86400
      );
    }

    case 'SUM': {
      const nums = collectStrictNumbers(args, ctx);
      return Array.isArray(nums) ? nums.reduce((a, b) => a + b, 0) : nums;
    }
    case 'PRODUCT': {
      const nums = collectStrictNumbers(args, ctx);
      if (!Array.isArray(nums)) return nums;
      return nums.length === 0 ? 0 : nums.reduce((a, b) => a * b, 1);
    }
    case 'AVERAGE': {
      const nums = collectStrictNumbers(args, ctx);
      if (!Array.isArray(nums)) return nums;
      return nums.length === 0 ? err('#DIV/0!') : nums.reduce((a, b) => a + b, 0) / nums.length;
    }
    case 'MIN': {
      const nums = collectStrictNumbers(args, ctx);
      if (!Array.isArray(nums)) return nums;
      return nums.length === 0 ? 0 : Math.min(...nums);
    }
    case 'MAX': {
      const nums = collectStrictNumbers(args, ctx);
      if (!Array.isArray(nums)) return nums;
      return nums.length === 0 ? 0 : Math.max(...nums);
    }
    case 'MEDIAN': {
      const nums = collectStrictNumbers(args, ctx);
      if (!Array.isArray(nums)) return nums;
      if (nums.length === 0) return err('#NUM!');
      const sorted = [...nums].sort((a, b) => a - b);
      const mid = Math.floor(sorted.length / 2);
      return sorted.length % 2 === 1 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
    }
    case 'STDEV':
    case 'STDEV.S': {
      const nums = collectStrictNumbers(args, ctx);
      if (!Array.isArray(nums)) return nums;
      if (nums.length < 2) return err('#DIV/0!');
      const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
      const variance = nums.reduce((acc, n) => acc + (n - mean) ** 2, 0) / (nums.length - 1);
      return Math.sqrt(variance);
    }
    case 'COUNT': {
      let count = 0;
      for (const arg of args) {
        const mat = ctx.resolveRangeMatrix(arg);
        if (mat) {
          for (const row of mat) {
            for (const v of row) if (typeof v === 'number' && Number.isFinite(v)) count += 1;
          }
        } else {
          const v = ctx.evalNode(arg);
          if (typeof v === 'number' && Number.isFinite(v)) count += 1;
        }
      }
      return count;
    }
    case 'COUNTA':
      return collectArgValues(args, ctx).filter((v) => v !== null && v !== '').length;
    case 'COUNTBLANK': {
      let blanks = 0;
      for (const arg of args) {
        const mat = ctx.resolveRangeMatrix(arg);
        if (mat) {
          blanks += mat.reduce((n, line) => n + line.filter((v) => v === null || v === '').length, 0) + blankPadding(arg, mat, ctx);
        } else {
          const v = ctx.evalNode(arg);
          if (v === null || v === '') blanks += 1;
        }
      }
      return blanks;
    }

    case 'LARGE':
    case 'SMALL': {
      if (args.length < 2) return err('#VALUE!');
      const nums = collectStrictNumbers([args[0]], ctx);
      if (!Array.isArray(nums)) return nums;
      const k = toNumber(ctx.evalNode(args[1]));
      if (k === null || k < 1 || k > nums.length) return err('#NUM!');
      const sorted = [...nums].sort((a, b) => (name === 'LARGE' ? b - a : a - b));
      return sorted[Math.floor(k) - 1];
    }

    case 'RANK':
    case 'RANK.EQ': {
      if (args.length < 2) return err('#VALUE!');
      const val = toStrictNumber(ctx.evalNode(args[0]));
      if (val === null) return err('#VALUE!');
      const nums = collectStrictNumbers([args[1]], ctx);
      if (!Array.isArray(nums)) return nums;
      const asc = args[2] ? (toNumber(ctx.evalNode(args[2])) ?? 0) !== 0 : false;
      const sorted = [...nums].sort((a, b) => (asc ? a - b : b - a));
      const idx = sorted.indexOf(val);
      return idx === -1 ? err('#N/A') : idx + 1;
    }

    case 'SUMPRODUCT': {
      if (args.length === 0) return err('#VALUE!');
      const mats = args.map((a) => ctx.resolveRangeMatrix(a));
      if (mats.some((m) => !m)) return err('#VALUE!');
      const shapes = mats.map((m, i) => {
        const dims = ctx.getRangeDims(args[i]);
        return dims ? { rows: dims.rows, cols: dims.cols } : { rows: m!.length, cols: m![0]?.length ?? 0 };
      });
      if (shapes.some((s) => s.rows !== shapes[0].rows || s.cols !== shapes[0].cols)) return err('#VALUE!');
      // Ranges read only up to the used area are shorter than their shape; the rest is blank (0).
      const rows = Math.max(...mats.map((m) => m!.length));
      const cols = Math.max(...mats.map((m) => m![0]?.length ?? 0));
      let total = 0;
      for (let r = 0; r < rows; r += 1) {
        for (let c = 0; c < cols; c += 1) {
          let prod = 1;
          for (const m of mats) {
            const v = m![r]?.[c] ?? null;
            if (isCellError(v)) return v;
            prod *= typeof v === 'number' ? v : 0;
          }
          total += prod;
        }
      }
      return total;
    }

    case 'SUBTOTAL': {
      if (args.length < 2) return err('#VALUE!');
      const code = Math.floor(toNumber(ctx.evalNode(args[0])) ?? 0) % 100;
      const rest = args.slice(1);
      if (code === 1) return evalFunction('AVERAGE', rest, ctx);
      if (code === 2) return evalFunction('COUNT', rest, ctx);
      if (code === 3) return evalFunction('COUNTA', rest, ctx);
      if (code === 4) return evalFunction('MAX', rest, ctx);
      if (code === 5) return evalFunction('MIN', rest, ctx);
      if (code === 6) return evalFunction('PRODUCT', rest, ctx);
      if (code === 7) return evalFunction('STDEV', rest, ctx);
      if (code === 9) return evalFunction('SUM', rest, ctx);
      return err('#VALUE!');
    }

    case 'ABS': {
      const v = ctx.evalNode(args[0]);
      if (isCellError(v)) return v;
      const n = toNumber(v);
      return n === null ? err('#VALUE!') : Math.abs(n);
    }
    case 'INT': {
      const v = ctx.evalNode(args[0]);
      if (isCellError(v)) return v;
      const n = toNumber(v);
      return n === null ? err('#VALUE!') : Math.floor(n);
    }
    case 'SIGN': {
      const v = ctx.evalNode(args[0]);
      if (isCellError(v)) return v;
      const n = toNumber(v);
      return n === null ? err('#VALUE!') : Math.sign(n);
    }
    case 'SQRT': {
      const v = ctx.evalNode(args[0]);
      if (isCellError(v)) return v;
      const n = toNumber(v);
      if (n === null) return err('#VALUE!');
      return n < 0 ? err('#NUM!') : Math.sqrt(n);
    }
    case 'POWER': {
      const a = toNumber(ctx.evalNode(args[0]));
      const b = toNumber(ctx.evalNode(args[1]));
      if (a === null || b === null) return err('#VALUE!');
      const res = a ** b;
      return Number.isFinite(res) ? res : err('#NUM!');
    }
    case 'MOD': {
      const a = toNumber(ctx.evalNode(args[0]));
      const b = toNumber(ctx.evalNode(args[1]));
      if (a === null || b === null) return err('#VALUE!');
      if (b === 0) return err('#DIV/0!');
      return ((a % b) + b) % b;
    }
    case 'ROUND':
    case 'ROUNDUP':
    case 'ROUNDDOWN': {
      const n = toNumber(ctx.evalNode(args[0]));
      const d = args[1] ? toNumber(ctx.evalNode(args[1])) : 0;
      if (n === null || d === null) return err('#VALUE!');
      const mode = name === 'ROUND' ? 'nearest' : name === 'ROUNDUP' ? 'up' : 'down';
      return roundDecimal(n, d, mode);
    }
    case 'FLOOR':
    case 'CEILING': {
      const n = toNumber(ctx.evalNode(args[0]));
      const sig = toNumber(ctx.evalNode(args[1]));
      if (n === null || sig === null) return err('#VALUE!');
      if (sig === 0) return 0;
      return name === 'FLOOR' ? Math.floor(n / sig) * sig : Math.ceil(n / sig) * sig;
    }

    case 'IF': {
      if (args.length < 2) return err('#VALUE!');
      const condVal = ctx.evalNode(args[0]);
      if (isCellError(condVal)) return condVal;
      const b = toBool(condVal);
      if (b === null) return err('#VALUE!');
      if (b) return ctx.evalNode(args[1]);
      return args[2] ? ctx.evalNode(args[2]) : false;
    }
    case 'IFS': {
      for (let i = 0; i + 1 < args.length; i += 2) {
        const cond = ctx.evalNode(args[i]);
        if (isCellError(cond)) return cond;
        const b = toBool(cond);
        if (b === null) return err('#VALUE!');
        if (b) return ctx.evalNode(args[i + 1]);
      }
      return err('#N/A');
    }
    case 'IFERROR': {
      if (args.length < 2) return err('#VALUE!');
      const v = ctx.evalNode(args[0]);
      return isCellError(v) ? ctx.evalNode(args[1]) : v;
    }
    case 'IFNA': {
      if (args.length < 2) return err('#VALUE!');
      const v = ctx.evalNode(args[0]);
      return isCellError(v) && v.error === '#N/A' ? ctx.evalNode(args[1]) : v;
    }
    case 'AND':
    case 'OR':
    case 'XOR': {
      const vals = collectArgValues(args, ctx);
      const bools: boolean[] = [];
      for (const v of vals) {
        if (isCellError(v)) return v;
        if (v === null || v === '') continue;
        const b = toBool(v);
        if (b !== null) bools.push(b);
      }
      if (bools.length === 0) return err('#VALUE!');
      if (name === 'AND') return bools.every(Boolean);
      if (name === 'OR') return bools.some(Boolean);
      return bools.filter(Boolean).length % 2 === 1;
    }
    case 'NOT': {
      const v = ctx.evalNode(args[0]);
      if (isCellError(v)) return v;
      const b = toBool(v);
      return b === null ? err('#VALUE!') : !b;
    }
    case 'SWITCH': {
      if (args.length < 3) return err('#VALUE!');
      const expr = ctx.evalNode(args[0]);
      if (isCellError(expr)) return expr;
      for (let i = 1; i + 1 < args.length; i += 2) {
        const k = ctx.evalNode(args[i]);
        if (compareLookupValues(expr, k) === 0) return ctx.evalNode(args[i + 1]);
      }
      return args.length % 2 === 0 ? ctx.evalNode(args[args.length - 1]) : err('#N/A');
    }

    case 'SUMIF':
      return evalCriteriaAggregate('sum', args, ctx, false);
    case 'SUMIFS':
      return evalCriteriaAggregate('sum', args, ctx, true);
    case 'COUNTIF':
      return evalCriteriaAggregate('count', args, ctx, false);
    case 'COUNTIFS':
      return evalCriteriaAggregate('count', args, ctx, true);
    case 'AVERAGEIF':
      return evalCriteriaAggregate('avg', args, ctx, false);
    case 'AVERAGEIFS':
      return evalCriteriaAggregate('avg', args, ctx, true);

    case 'VLOOKUP': {
      if (args.length < 3) return err('#VALUE!');
      const key = ctx.evalNode(args[0]);
      if (isCellError(key)) return key;
      const table = ctx.resolveRangeMatrix(args[1]);
      const colIdx = Math.floor(toNumber(ctx.evalNode(args[2])) ?? 0);
      if (!table || colIdx < 1) return err('#VALUE!');
      if (colIdx > (ctx.getRangeDims(args[1])?.cols ?? table[0]?.length ?? 0)) return err('#REF!');
      const approx = args[3] ? (toBool(ctx.evalNode(args[3])) ?? true) : true;
      if (!approx) {
        for (const row of table) {
          if (compareLookupValues(row[0] ?? null, key) === 0) return row[colIdx - 1] ?? 0;
        }
        return err('#N/A');
      }
      let bestRow: CellValue[] | null = null;
      for (const row of table) {
        if (compareLookupValues(row[0] ?? null, key) <= 0) bestRow = row;
      }
      return bestRow ? (bestRow[colIdx - 1] ?? 0) : err('#N/A');
    }
    case 'HLOOKUP': {
      if (args.length < 3) return err('#VALUE!');
      const key = ctx.evalNode(args[0]);
      if (isCellError(key)) return key;
      const table = ctx.resolveRangeMatrix(args[1]);
      const rowIdx = Math.floor(toNumber(ctx.evalNode(args[2])) ?? 0);
      if (!table || rowIdx < 1) return err('#VALUE!');
      if (rowIdx > (ctx.getRangeDims(args[1])?.rows ?? table.length)) return err('#REF!');
      const approx = args[3] ? (toBool(ctx.evalNode(args[3])) ?? true) : true;
      const header = table[0] ?? [];
      if (!approx) {
        for (let c = 0; c < header.length; c += 1) {
          if (compareLookupValues(header[c] ?? null, key) === 0) return table[rowIdx - 1]?.[c] ?? 0;
        }
        return err('#N/A');
      }
      let bestCol = -1;
      for (let c = 0; c < header.length; c += 1) {
        if (compareLookupValues(header[c] ?? null, key) <= 0) bestCol = c;
      }
      return bestCol >= 0 ? (table[rowIdx - 1]?.[bestCol] ?? 0) : err('#N/A');
    }
    case 'XLOOKUP': {
      if (args.length < 3) return err('#VALUE!');
      const key = ctx.evalNode(args[0]);
      if (isCellError(key)) return key;
      const lookupMat = ctx.resolveRangeMatrix(args[1]);
      const retMat = ctx.resolveRangeMatrix(args[2]);
      if (!lookupMat || !retMat) return err('#VALUE!');
      const lookupFlat = lookupMat.flat();
      const retFlat = retMat.flat();
      for (let i = 0; i < lookupFlat.length; i += 1) {
        if (compareLookupValues(lookupFlat[i] ?? null, key) === 0) return retFlat[i] ?? null;
      }
      return args[3] ? ctx.evalNode(args[3]) : err('#N/A');
    }
    case 'INDEX': {
      if (args.length < 2) return err('#VALUE!');
      const mat = ctx.resolveRangeMatrix(args[0]);
      if (!mat) return err('#VALUE!');
      const r = Math.floor(toNumber(ctx.evalNode(args[1])) ?? 1);
      const c = args[2] ? Math.floor(toNumber(ctx.evalNode(args[2])) ?? 1) : 1;
      const dims = ctx.getRangeDims(args[0]);
      if (r < 1 || c < 1 || r > (dims?.rows ?? mat.length) || c > (dims?.cols ?? (mat[0]?.length ?? 0))) return err('#REF!');
      return mat[r - 1]?.[c - 1] ?? 0;
    }
    case 'MATCH': {
      if (args.length < 2) return err('#VALUE!');
      const key = ctx.evalNode(args[0]);
      if (isCellError(key)) return key;
      const mat = ctx.resolveRangeMatrix(args[1]);
      if (!mat) return err('#VALUE!');
      const flat = mat.flat();
      const matchType = args[2] ? Math.trunc(toNumber(ctx.evalNode(args[2])) ?? 1) : 1;
      if (matchType === 0) {
        for (let i = 0; i < flat.length; i += 1) {
          if (matchesCriteria(flat[i] ?? null, key)) return i + 1;
        }
        return err('#N/A');
      }
      let best = -1;
      for (let i = 0; i < flat.length; i += 1) {
        const cmp = compareLookupValues(flat[i] ?? null, key);
        if (matchType > 0 ? cmp <= 0 : cmp >= 0) best = i + 1;
      }
      return best > 0 ? best : err('#N/A');
    }
    case 'CHOOSE': {
      if (args.length < 2) return err('#VALUE!');
      const idx = Math.floor(toNumber(ctx.evalNode(args[0])) ?? 0);
      if (idx < 1 || idx >= args.length) return err('#VALUE!');
      return ctx.evalNode(args[idx]);
    }
    case 'ROW': {
      if (args.length === 0) return ctx.currentRow + 1;
      const dims = ctx.getRangeDims(args[0]);
      return dims ? dims.startRow + 1 : err('#VALUE!');
    }
    case 'COLUMN': {
      if (args.length === 0) return ctx.currentCol + 1;
      const dims = ctx.getRangeDims(args[0]);
      return dims ? dims.startCol + 1 : err('#VALUE!');
    }
    case 'ROWS': {
      const dims = ctx.getRangeDims(args[0]);
      return dims ? dims.rows : err('#VALUE!');
    }
    case 'COLUMNS': {
      const dims = ctx.getRangeDims(args[0]);
      return dims ? dims.cols : err('#VALUE!');
    }

    case 'CONCAT':
    case 'CONCATENATE':
      return collectArgValues(args, ctx).map(toText).join('');
    case 'TEXTJOIN': {
      if (args.length < 3) return err('#VALUE!');
      const delim = toText(ctx.evalNode(args[0]));
      const ignoreEmpty = Boolean(toBool(ctx.evalNode(args[1])));
      const vals = collectArgValues(args.slice(2), ctx).map(toText);
      return (ignoreEmpty ? vals.filter((s) => s.length > 0) : vals).join(delim);
    }
    case 'LEFT': {
      const s = toText(ctx.evalNode(args[0]));
      const n = args[1] ? Math.max(0, Math.floor(toNumber(ctx.evalNode(args[1])) ?? 1)) : 1;
      return s.slice(0, n);
    }
    case 'RIGHT': {
      const s = toText(ctx.evalNode(args[0]));
      const n = args[1] ? Math.max(0, Math.floor(toNumber(ctx.evalNode(args[1])) ?? 1)) : 1;
      return n === 0 ? '' : s.slice(-n);
    }
    case 'MID': {
      const s = toText(ctx.evalNode(args[0]));
      const start = Math.floor(toNumber(ctx.evalNode(args[1])) ?? 1);
      const count = Math.floor(toNumber(ctx.evalNode(args[2])) ?? 0);
      if (start < 1 || count < 0) return err('#VALUE!');
      return s.slice(start - 1, start - 1 + count);
    }
    case 'LEN':
      return toText(ctx.evalNode(args[0])).length;
    case 'TRIM':
      return toText(ctx.evalNode(args[0])).trim().replace(/\s+/g, ' ');
    case 'UPPER':
      return toText(ctx.evalNode(args[0])).toUpperCase();
    case 'LOWER':
      return toText(ctx.evalNode(args[0])).toLowerCase();
    case 'PROPER':
      return toText(ctx.evalNode(args[0])).replace(/\w\S*/g, (w) => w[0].toUpperCase() + w.slice(1).toLowerCase());
    case 'FIND':
    case 'SEARCH': {
      const needle = toText(ctx.evalNode(args[0]));
      const hay = toText(ctx.evalNode(args[1]));
      const start = args[2] ? Math.floor(toNumber(ctx.evalNode(args[2])) ?? 1) : 1;
      if (start < 1) return err('#VALUE!');
      const idx = name === 'FIND'
        ? hay.indexOf(needle, start - 1)
        : hay.toLowerCase().indexOf(needle.toLowerCase(), start - 1);
      return idx === -1 ? err('#VALUE!') : idx + 1;
    }
    case 'SUBSTITUTE': {
      const s = toText(ctx.evalNode(args[0]));
      const oldText = toText(ctx.evalNode(args[1]));
      const newText = toText(ctx.evalNode(args[2]));
      if (!oldText) return s;
      const inst = args[3] ? Math.floor(toNumber(ctx.evalNode(args[3])) ?? 0) : 0;
      if (inst <= 0) return s.split(oldText).join(newText);
      let count = 0;
      let idx = 0;
      while ((idx = s.indexOf(oldText, idx)) !== -1) {
        count += 1;
        if (count === inst) return `${s.slice(0, idx)}${newText}${s.slice(idx + oldText.length)}`;
        idx += oldText.length;
      }
      return s;
    }
    case 'REPLACE': {
      const s = toText(ctx.evalNode(args[0]));
      const start = Math.floor(toNumber(ctx.evalNode(args[1])) ?? 1);
      const count = Math.floor(toNumber(ctx.evalNode(args[2])) ?? 0);
      const repl = toText(ctx.evalNode(args[3]));
      if (start < 1 || count < 0) return err('#VALUE!');
      return `${s.slice(0, start - 1)}${repl}${s.slice(start - 1 + count)}`;
    }
    case 'REPT': {
      const s = toText(ctx.evalNode(args[0]));
      const n = Math.floor(toNumber(ctx.evalNode(args[1])) ?? 0);
      return n < 0 ? err('#VALUE!') : s.repeat(Math.min(n, 2000));
    }
    case 'VALUE': {
      const v = ctx.evalNode(args[0]);
      if (isCellError(v)) return v;
      const n = toStrictNumber(v);
      return n === null ? err('#VALUE!') : n;
    }
    case 'TEXT': {
      const val = ctx.evalNode(args[0]);
      const fmt = toText(ctx.evalNode(args[1]));
      return formatCellValue(val, fmt).text;
    }

    case 'DATE': {
      const y = Math.floor(toNumber(ctx.evalNode(args[0])) ?? 0);
      const m = Math.floor(toNumber(ctx.evalNode(args[1])) ?? 1);
      const d = Math.floor(toNumber(ctx.evalNode(args[2])) ?? 1);
      const dt = new Date(Date.UTC(y, m - 1, d));
      return Math.round((dt.getTime() - Date.UTC(1899, 11, 30)) / 86_400_000);
    }
    case 'YEAR': {
      const s = toNumber(ctx.evalNode(args[0]));
      return s === null ? err('#VALUE!') : excelSerialToDate(s).getUTCFullYear();
    }
    case 'MONTH': {
      const s = toNumber(ctx.evalNode(args[0]));
      return s === null ? err('#VALUE!') : excelSerialToDate(s).getUTCMonth() + 1;
    }
    case 'DAY': {
      const s = toNumber(ctx.evalNode(args[0]));
      return s === null ? err('#VALUE!') : excelSerialToDate(s).getUTCDate();
    }
    case 'DAYS': {
      const endD = toNumber(ctx.evalNode(args[0]));
      const startD = toNumber(ctx.evalNode(args[1]));
      return endD === null || startD === null ? err('#VALUE!') : Math.trunc(endD - startD);
    }
    case 'WEEKDAY': {
      const s = toNumber(ctx.evalNode(args[0]));
      if (s === null) return err('#VALUE!');
      const returnType = args[1] ? Math.trunc(toNumber(ctx.evalNode(args[1])) ?? 1) : 1;
      const dow = excelSerialToDate(s).getUTCDay(); // 0=Sun
      if (returnType === 2) return dow === 0 ? 7 : dow;
      if (returnType === 3) return dow === 0 ? 6 : dow - 1;
      return dow + 1;
    }
    case 'EOMONTH': {
      const s = toNumber(ctx.evalNode(args[0]));
      const months = toNumber(ctx.evalNode(args[1]));
      if (s === null || months === null) return err('#VALUE!');
      const dt = excelSerialToDate(s);
      const target = new Date(Date.UTC(dt.getUTCFullYear(), dt.getUTCMonth() + Math.trunc(months) + 1, 0));
      return Math.round((target.getTime() - Date.UTC(1899, 11, 30)) / 86_400_000);
    }

    case 'ISBLANK': {
      const v = ctx.evalNode(args[0]);
      return v === null || v === '';
    }
    case 'ISNUMBER':
      return typeof ctx.evalNode(args[0]) === 'number';
    case 'ISTEXT':
      return typeof ctx.evalNode(args[0]) === 'string';
    case 'ISERROR':
      return isCellError(ctx.evalNode(args[0]));
    case 'ISNA': {
      const v = ctx.evalNode(args[0]);
      return isCellError(v) && v.error === '#N/A';
    }

    default:
      return err('#NAME?');
  }
}
