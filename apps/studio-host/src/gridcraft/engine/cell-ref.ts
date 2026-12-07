export interface CellCoord {
  row: number;
  col: number;
  absRow: boolean;
  absCol: boolean;
}

export interface RangeCoord {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export function colIndexToName(col: number): string {
  if (!Number.isFinite(col) || col < 0) return 'A';
  let n = Math.floor(col) + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

export function colNameToIndex(name: string): number {
  const upper = name.trim().toUpperCase();
  if (!/^[A-Z]{1,3}$/.test(upper)) return -1;
  let col = 0;
  for (let i = 0; i < upper.length; i += 1) {
    col = col * 26 + (upper.charCodeAt(i) - 64);
  }
  return col - 1;
}

export function parseCellRef(ref: string): CellCoord | null {
  const match = /^\s*(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})\s*$/.exec(ref);
  if (!match) return null;
  const col = colNameToIndex(match[2]);
  const row = Number.parseInt(match[4], 10) - 1;
  if (col < 0 || row < 0 || row > 1048575) return null;
  return {
    row,
    col,
    absCol: match[1] === '$',
    absRow: match[3] === '$',
  };
}

export function formatCellRef(
  row: number,
  col: number,
  absRow = false,
  absCol = false,
): string {
  return `${absCol ? '$' : ''}${colIndexToName(col)}${absRow ? '$' : ''}${row + 1}`;
}

export function normalizeRange(a: { row: number; col: number }, b: { row: number; col: number }): RangeCoord {
  return {
    startRow: Math.min(a.row, b.row),
    startCol: Math.min(a.col, b.col),
    endRow: Math.max(a.row, b.row),
    endCol: Math.max(a.col, b.col),
  };
}

export function parseRangeRef(ref: string): RangeCoord | null {
  const parts = ref.split(':');
  if (parts.length === 1) {
    const single = parseCellRef(parts[0]);
    if (!single) return null;
    return {
      startRow: single.row,
      startCol: single.col,
      endRow: single.row,
      endCol: single.col,
    };
  }
  if (parts.length === 2) {
    const left = parseCellRef(parts[0]);
    const right = parseCellRef(parts[1]);
    if (!left || !right) return null;
    return normalizeRange(left, right);
  }
  return null;
}

export function formatRangeRef(r1: number, c1: number, r2: number, c2: number): string {
  const norm = normalizeRange({ row: r1, col: c1 }, { row: r2, col: c2 });
  if (norm.startRow === norm.endRow && norm.startCol === norm.endCol) {
    return formatCellRef(norm.startRow, norm.startCol);
  }
  return `${formatCellRef(norm.startRow, norm.startCol)}:${formatCellRef(norm.endRow, norm.endCol)}`;
}

/** Shifts non-absolute cell references in a formula while preserving string literals and sheet prefixes. */
export function shiftFormulaRefs(formula: string, dRow: number, dCol: number): string {
  if (!formula.startsWith('=') || (dRow === 0 && dCol === 0)) return formula;
  let out = '';
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      let end = i + 1;
      while (end < formula.length) {
        if (formula[end] === '"') {
          if (formula[end + 1] === '"') {
            end += 2;
            continue;
          }
          end += 1;
          break;
        }
        end += 1;
      }
      out += formula.slice(i, end);
      i = end;
      continue;
    }
    if (ch === "'") {
      let end = i + 1;
      while (end < formula.length) {
        if (formula[end] === "'") {
          if (formula[end + 1] === "'") {
            end += 2;
            continue;
          }
          end += 1;
          break;
        }
        end += 1;
      }
      out += formula.slice(i, end);
      i = end;
      continue;
    }
    const prev = i > 0 ? formula[i - 1] : '';
    const isStartBoundary = !/[A-Za-z0-9_.]/.test(prev);
    if (isStartBoundary && (ch === '$' || /[A-Za-z]/.test(ch))) {
      const slice = formula.slice(i);
      const match = /^(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})(?![A-Za-z0-9_(])/.exec(slice);
      if (match) {
        const colIdx = colNameToIndex(match[2]);
        const rowIdx = Number.parseInt(match[4], 10) - 1;
        if (colIdx >= 0 && colIdx <= 16383 && rowIdx >= 0 && rowIdx <= 1048575) {
          const absCol = match[1] === '$';
          const absRow = match[3] === '$';
          const nextCol = absCol ? colIdx : Math.max(0, colIdx + dCol);
          const nextRow = absRow ? rowIdx : Math.max(0, rowIdx + dRow);
          out += formatCellRef(nextRow, nextCol, absRow, absCol);
          i += match[0].length;
          continue;
        }
      }
    }
    out += ch;
    i += 1;
  }
  return out;
}
