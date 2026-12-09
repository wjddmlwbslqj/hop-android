import { normalizeRange, shiftFormulaRefs, type RangeCoord } from './cell-ref';
import { formatCellValue } from './number-format';
import {
  cellKey,
  getCell,
  type CellData,
  type ConditionalRule,
  type Worksheet,
} from './workbook-model';

export function sortRange(
  sheet: Worksheet,
  range: RangeCoord,
  sortCol: number,
  ascending: boolean,
  hasHeader = true,
): void {
  const norm = normalizeRange({ row: range.startRow, col: range.startCol }, { row: range.endRow, col: range.endCol });
  const dataStartRow = hasHeader && norm.endRow > norm.startRow ? norm.startRow + 1 : norm.startRow;
  if (dataStartRow > norm.endRow) return;

  const rows: Array<{
    sortVal: CellData['value'];
    cells: Array<CellData | undefined>;
    /** Row the cells came from: formulas move with the row, so relative references move with them. */
    fromRow: number;
  }> = [];

  for (let r = dataStartRow; r <= norm.endRow; r += 1) {
    const rowCells: Array<CellData | undefined> = [];
    for (let c = norm.startCol; c <= norm.endCol; c += 1) {
      const item = getCell(sheet, r, c);
      rowCells.push(item ? { ...item, style: item.style ? { ...item.style } : undefined } : undefined);
      delete sheet.cells[cellKey(r, c)];
    }
    const keyCell = rowCells[sortCol - norm.startCol] ?? rowCells[0];
    rows.push({
      sortVal: keyCell?.value ?? null,
      cells: rowCells,
      fromRow: r,
    });
  }

  rows.sort((a, b) => {
    const va = a.sortVal;
    const vb = b.sortVal;
    const aEmpty = va === null || va === '';
    const bEmpty = vb === null || vb === '';
    if (aEmpty && bEmpty) return 0;
    if (aEmpty) return 1;
    if (bEmpty) return -1;

    let cmp = 0;
    if (typeof va === 'number' && typeof vb === 'number') {
      cmp = va - vb;
    } else {
      cmp = String(va).localeCompare(String(vb), undefined, { numeric: true, sensitivity: 'base' });
    }
    return ascending ? cmp : -cmp;
  });

  for (let i = 0; i < rows.length; i += 1) {
    const targetRow = dataStartRow + i;
    const shift = targetRow - rows[i].fromRow;
    for (let dc = 0; dc < rows[i].cells.length; dc += 1) {
      const cell = rows[i].cells[dc];
      if (!cell) continue;
      // Like a copy to the new row (Excel sorts the same way): `=A1*10` that moves from row 1 to
      // row 3 becomes `=A3*10`, so it keeps pointing at the data of its own row.
      const moved = shift !== 0 && cell.raw.startsWith('=') ? { ...cell, raw: shiftFormulaRefs(cell.raw, shift, 0) } : cell;
      sheet.cells[cellKey(targetRow, norm.startCol + dc)] = moved;
    }
  }
}

export function getColumnFilterValues(sheet: Worksheet, col: number): string[] {
  const filter = sheet.filter;
  if (!filter) return [];
  const seen = new Set<string>();
  for (let r = filter.range.startRow + 1; r <= filter.range.endRow; r += 1) {
    const cell = getCell(sheet, r, col);
    const txt = formatCellValue(cell?.value ?? null, cell?.style?.numFmt).text;
    seen.add(txt);
  }
  return [...seen].sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
}

export function computeHiddenFilterRows(sheet: Worksheet): Set<number> {
  const hidden = new Set<number>();
  const filter = sheet.filter;
  if (!filter) return hidden;
  const activeCols = Object.entries(filter.columns).map(([col, allowed]) => ({
    col: Number(col),
    allowed: new Set(allowed),
  }));
  if (activeCols.length === 0) return hidden;

  for (let r = filter.range.startRow + 1; r <= filter.range.endRow; r += 1) {
    for (const rule of activeCols) {
      const cell = getCell(sheet, r, rule.col);
      const txt = formatCellValue(cell?.value ?? null, cell?.style?.numFmt).text;
      if (!rule.allowed.has(txt)) {
        hidden.add(r);
        break;
      }
    }
  }
  return hidden;
}

export function autoFillRange(sheet: Worksheet, source: RangeCoord, target: RangeCoord): void {
  const s = normalizeRange({ row: source.startRow, col: source.startCol }, { row: source.endRow, col: source.endCol });
  const t = normalizeRange({ row: target.startRow, col: target.startCol }, { row: target.endRow, col: target.endCol });
  const srcRows = s.endRow - s.startRow + 1;
  const srcCols = s.endCol - s.startCol + 1;

  for (let r = t.startRow; r <= t.endRow; r += 1) {
    for (let c = t.startCol; c <= t.endCol; c += 1) {
      if (r >= s.startRow && r <= s.endRow && c >= s.startCol && c <= s.endCol) continue;
      const srcOffsetR = ((r - s.startRow) % srcRows + srcRows) % srcRows;
      const srcOffsetC = ((c - s.startCol) % srcCols + srcCols) % srcCols;
      const srcRow = s.startRow + srcOffsetR;
      const srcCol = s.startCol + srcOffsetC;
      const srcCell = getCell(sheet, srcRow, srcCol);
      if (!srcCell) continue;

      if (srcCell.raw.startsWith('=')) {
        const nextRaw = shiftFormulaRefs(srcCell.raw, r - srcRow, c - srcCol);
        sheet.cells[cellKey(r, c)] = {
          raw: nextRaw,
          value: null,
          ...(srcCell.style ? { style: { ...srcCell.style } } : {}),
        };
        continue;
      }

      // Detect arithmetic progression for consecutive numeric sources
      if (srcRows >= 2 && (r > s.endRow || r < s.startRow) && c >= s.startCol && c <= s.endCol) {
        const v0 = getCell(sheet, s.startRow, c)?.value;
        const v1 = getCell(sheet, s.startRow + 1, c)?.value;
        if (typeof v0 === 'number' && typeof v1 === 'number') {
          const step = v1 - v0;
          const nextNum = v0 + (r - s.startRow) * step;
          sheet.cells[cellKey(r, c)] = {
            raw: String(nextNum),
            value: nextNum,
            ...(srcCell.style ? { style: { ...srcCell.style } } : {}),
          };
          continue;
        }
      }

      sheet.cells[cellKey(r, c)] = {
        raw: srcCell.raw,
        value: srcCell.value,
        ...(srcCell.style ? { style: { ...srcCell.style } } : {}),
      };
    }
  }
}

export interface ConditionalRenderResult {
  bg?: string;
  color?: string;
  dataBarPct?: number;
  dataBarColor?: string;
}

function inRuleRange(r: number, c: number, range: RangeCoord): boolean {
  return r >= range.startRow && r <= range.endRow && c >= range.startCol && c <= range.endCol;
}

function collectRangeNumbers(sheet: Worksheet, range: RangeCoord): { min: number; max: number } {
  let min = Number.POSITIVE_INFINITY;
  let max = Number.NEGATIVE_INFINITY;
  for (let r = range.startRow; r <= range.endRow; r += 1) {
    for (let c = range.startCol; c <= range.endCol; c += 1) {
      const val = getCell(sheet, r, c)?.value;
      if (typeof val === 'number' && Number.isFinite(val)) {
        if (val < min) min = val;
        if (val > max) max = val;
      }
    }
  }
  return { min, max };
}

function interpolateHex(hexA: string, hexB: string, ratio: number): string {
  const t = Math.max(0, Math.min(1, ratio));
  const parse = (h: string) => {
    const clean = h.replace('#', '');
    const n = Number.parseInt(clean.length === 3 ? clean.replace(/./g, '$&$&') : clean, 16);
    return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
  };
  const [r1, g1, b1] = parse(hexA);
  const [r2, g2, b2] = parse(hexB);
  const mix = (a: number, b: number) => Math.round(a + (b - a) * t);
  return `rgb(${mix(r1, r2)}, ${mix(g1, g2)}, ${mix(b1, b2)})`;
}

export function evaluateConditionalFormat(
  sheet: Worksheet,
  row: number,
  col: number,
): ConditionalRenderResult {
  let out: ConditionalRenderResult = {};
  if (sheet.conditionalRules.length === 0) return out;
  const cell = getCell(sheet, row, col);
  const val = cell?.value ?? null;

  for (const rule of sheet.conditionalRules as ConditionalRule[]) {
    if (!inRuleRange(row, col, rule.range)) continue;

    if (rule.kind === 'colorScale' && typeof val === 'number' && Number.isFinite(val)) {
      const { min, max } = collectRangeNumbers(sheet, rule.range);
      if (max > min) {
        const ratio = (val - min) / (max - min);
        const low = rule.minColor ?? '#FCA5A5';
        const mid = rule.midColor ?? '#FEF08A';
        const high = rule.maxColor ?? '#86EFAC';
        out = {
          ...out,
          bg: ratio <= 0.5 ? interpolateHex(low, mid, ratio * 2) : interpolateHex(mid, high, (ratio - 0.5) * 2),
        };
      }
      continue;
    }

    if (rule.kind === 'dataBar' && typeof val === 'number' && Number.isFinite(val)) {
      const { min, max } = collectRangeNumbers(sheet, rule.range);
      const baseMin = Math.min(0, min);
      const span = Math.max(1e-9, max - baseMin);
      const pct = Math.max(0, Math.min(100, ((val - baseMin) / span) * 100));
      out = {
        ...out,
        dataBarPct: Math.round(pct),
        dataBarColor: rule.barColor ?? 'rgba(37, 99, 235, 0.22)',
      };
      continue;
    }

    if (rule.kind === 'gt' || rule.kind === 'lt' || rule.kind === 'eq' || rule.kind === 'contains') {
      const opNum = Number(rule.operand);
      let matched = false;
      if (rule.kind === 'gt' && typeof val === 'number' && !Number.isNaN(opNum)) matched = val > opNum;
      else if (rule.kind === 'lt' && typeof val === 'number' && !Number.isNaN(opNum)) matched = val < opNum;
      else if (rule.kind === 'eq') {
        matched = typeof val === 'number' && !Number.isNaN(opNum)
          ? val === opNum
          : String(val ?? '').toLowerCase() === rule.operand.toLowerCase();
      } else if (rule.kind === 'contains' && val !== null) {
        matched = String(val).toLowerCase().includes(rule.operand.toLowerCase());
      }
      if (matched) {
        out = { ...out, bg: rule.bg, color: rule.color };
      }
    }
  }
  return out;
}
