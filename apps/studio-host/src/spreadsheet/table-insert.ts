import { recalculateWorkbook } from './engine/calc-engine';
import { normalizeRange, type RangeCoord } from './engine/cell-ref';
import { formatCellValue } from './engine/number-format';
import { getCell, type Workbook } from './engine/workbook-model';

export interface SheetTableCellSnapshot {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  color?: string;
  bg?: string;
  hAlign?: 'left' | 'center' | 'right';
  fontSizePt?: number;
  isHeader?: boolean;
}

export interface SheetTableSnapshot {
  rows: number;
  cols: number;
  cells: SheetTableCellSnapshot[][];
  merges: RangeCoord[];
}

interface TableNativeDoc {
  getParagraphCount(sec: number): number;
  getParagraphLength(sec: number, para: number): number;
  createTable(sec: number, para: number, charOffset: number, rowCount: number, colCount: number): string;
  mergeTableCells(
    sec: number,
    parentPara: number,
    controlIdx: number,
    startRow: number,
    startCol: number,
    endRow: number,
    endCol: number,
  ): string;
  getTableCellBboxes(sec: number, parentPara: number, controlIdx: number): string;
  setCellProperties(sec: number, parentPara: number, controlIdx: number, cellIdx: number, json: string): string;
  splitParagraphInCell(
    sec: number,
    parentPara: number,
    controlIdx: number,
    cellIdx: number,
    cellPara: number,
    charOffset: number,
  ): string;
  insertTextInCell(
    sec: number,
    parentPara: number,
    controlIdx: number,
    cellIdx: number,
    cellPara: number,
    charOffset: number,
    text: string,
  ): string;
  applyParaFormatInCell(
    sec: number,
    parentPara: number,
    controlIdx: number,
    cellIdx: number,
    cellPara: number,
    propsJson: string,
  ): string;
  applyCharFormatInCell(
    sec: number,
    parentPara: number,
    controlIdx: number,
    cellIdx: number,
    cellPara: number,
    start: number,
    end: number,
    propsJson: string,
  ): string;
}

interface CursorPosLike {
  sectionIndex?: number;
  paragraphIndex?: number;
  charOffset?: number;
  parentParaIndex?: number;
}

export interface TableInputHandlerLike {
  executeOperation?: (desc: {
    kind: 'snapshot';
    operationType: string;
    operation: (wasm: unknown) => unknown;
  }) => void;
  getCursorPosition?: () => CursorPosLike;
  getPosition?: () => CursorPosLike;
  cursor?: {
    getPosition?: () => CursorPosLike;
  };
}

function normalizeSixHex(value: string | undefined): string | undefined {
  if (!value) return undefined;
  const cleaned = value.trim().replace(/^#/, '');
  if (!/^[0-9a-fA-F]{6}$/.test(cleaned)) return undefined;
  return `#${cleaned.toLowerCase()}`;
}

export function buildSheetTableSnapshot(
  workbook: Workbook,
  sheetIndex: number,
  rows: number,
  cols: number,
  options?: { headerRow?: boolean },
): SheetTableSnapshot {
  recalculateWorkbook(workbook);
  const sheet = workbook.sheets[sheetIndex] ?? workbook.sheets[0];
  const rowCount = Math.max(1, Math.trunc(rows));
  const colCount = Math.max(1, Math.trunc(cols));

  const cells: SheetTableCellSnapshot[][] = [];
  for (let r = 0; r < rowCount; r += 1) {
    const rowCells: SheetTableCellSnapshot[] = [];
    for (let c = 0; c < colCount; c += 1) {
      const cell = sheet ? getCell(sheet, r, c) : undefined;
      const text = cell ? formatCellValue(cell.value, cell.style?.numFmt).text : '';
      const style = cell?.style;
      const defaultAlign =
        cell && typeof cell.value === 'number'
          ? 'right'
          : cell && typeof cell.value === 'boolean'
            ? 'center'
            : undefined;
      rowCells.push({
        text,
        bold: style?.bold,
        italic: style?.italic,
        underline: style?.underline,
        strikethrough: style?.strikethrough,
        color: normalizeSixHex(style?.color),
        bg: normalizeSixHex(style?.bg),
        hAlign: style?.hAlign ?? defaultAlign,
        fontSizePt: style?.fontSizePt,
        ...(options?.headerRow && r === 0 ? { isHeader: true } : {}),
      });
    }
    cells.push(rowCells);
  }

  const merges: RangeCoord[] = [];
  for (const m of sheet?.merges ?? []) {
    const norm = normalizeRange({ row: m.startRow, col: m.startCol }, { row: m.endRow, col: m.endCol });
    if (norm.startRow >= rowCount || norm.startCol >= colCount) continue;
    const endRow = Math.min(rowCount - 1, norm.endRow);
    const endCol = Math.min(colCount - 1, norm.endCol);
    if (endRow > norm.startRow || endCol > norm.startCol) {
      merges.push({ startRow: norm.startRow, startCol: norm.startCol, endRow, endCol });
    }
  }

  return { rows: rowCount, cols: colCount, cells, merges };
}

export function buildSheetRangeSnapshot(
  workbook: Workbook,
  sheetIndex: number,
  range: RangeCoord,
): SheetTableSnapshot {
  recalculateWorkbook(workbook);
  const sheet = workbook.sheets[sheetIndex] ?? workbook.sheets[0];
  const norm = normalizeRange(
    { row: range.startRow, col: range.startCol },
    { row: range.endRow, col: range.endCol },
  );
  const rowCount = Math.max(1, norm.endRow - norm.startRow + 1);
  const colCount = Math.max(1, norm.endCol - norm.startCol + 1);

  const cells: SheetTableCellSnapshot[][] = [];
  for (let r = norm.startRow; r <= norm.endRow; r += 1) {
    const rowCells: SheetTableCellSnapshot[] = [];
    for (let c = norm.startCol; c <= norm.endCol; c += 1) {
      const cell = sheet ? getCell(sheet, r, c) : undefined;
      const text = cell ? formatCellValue(cell.value, cell.style?.numFmt).text : '';
      const style = cell?.style;
      const defaultAlign =
        cell && typeof cell.value === 'number'
          ? 'right'
          : cell && typeof cell.value === 'boolean'
            ? 'center'
            : undefined;
      rowCells.push({
        text,
        bold: style?.bold,
        italic: style?.italic,
        underline: style?.underline,
        strikethrough: style?.strikethrough,
        color: normalizeSixHex(style?.color),
        bg: normalizeSixHex(style?.bg),
        hAlign: style?.hAlign ?? defaultAlign,
        fontSizePt: style?.fontSizePt,
        ...(r === norm.startRow ? { isHeader: true } : {}),
      });
    }
    cells.push(rowCells);
  }

  const merges: RangeCoord[] = [];
  for (const m of sheet?.merges ?? []) {
    const mn = normalizeRange({ row: m.startRow, col: m.startCol }, { row: m.endRow, col: m.endCol });
    if (mn.endRow < norm.startRow || mn.startRow > norm.endRow || mn.endCol < norm.startCol || mn.startCol > norm.endCol) {
      continue;
    }
    const startRow = Math.max(0, mn.startRow - norm.startRow);
    const startCol = Math.max(0, mn.startCol - norm.startCol);
    const endRow = Math.min(rowCount - 1, mn.endRow - norm.startRow);
    const endCol = Math.min(colCount - 1, mn.endCol - norm.startCol);
    if (endRow > startRow || endCol > startCol) {
      merges.push({ startRow, startCol, endRow, endCol });
    }
  }

  return { rows: rowCount, cols: colCount, cells, merges };
}

function writeSnapshotIntoDoc(
  rawDoc: TableNativeDoc,
  pos: CursorPosLike,
  snapshot: SheetTableSnapshot,
): { ok: boolean; sec: number; paraIdx?: number; controlIdx?: number } {
  const sec = Math.max(0, pos.sectionIndex ?? 0);
  const paraCount = Math.max(1, rawDoc.getParagraphCount(sec));
  const rawPara = pos.parentParaIndex !== undefined ? pos.parentParaIndex : (pos.paragraphIndex ?? 0);
  const paraIdx = Math.max(0, Math.min(paraCount - 1, rawPara));
  const paraLen = Math.max(0, rawDoc.getParagraphLength(sec, paraIdx));
  const charOffset =
    pos.parentParaIndex !== undefined
      ? paraLen
      : Math.max(0, Math.min(paraLen, pos.charOffset ?? paraLen));

  const created = JSON.parse(rawDoc.createTable(sec, paraIdx, charOffset, snapshot.rows, snapshot.cols)) as {
    ok?: boolean;
    paraIdx?: number;
    controlIdx?: number;
  };
  if (!created?.ok || typeof created.paraIdx !== 'number') {
    return { ok: false, sec };
  }
  const tablePara = created.paraIdx;
  const ci = created.controlIdx ?? 0;

  for (const m of snapshot.merges) {
    const startRow = Math.max(0, Math.min(snapshot.rows - 1, m.startRow));
    const startCol = Math.max(0, Math.min(snapshot.cols - 1, m.startCol));
    const endRow = Math.max(startRow, Math.min(snapshot.rows - 1, m.endRow));
    const endCol = Math.max(startCol, Math.min(snapshot.cols - 1, m.endCol));
    if (endRow > startRow || endCol > startCol) {
      rawDoc.mergeTableCells(sec, tablePara, ci, startRow, startCol, endRow, endCol);
    }
  }

  const bboxes = JSON.parse(rawDoc.getTableCellBboxes(sec, tablePara, ci)) as Array<{
    cellIdx: number;
    row: number;
    col: number;
  }>;
  const cellIndexAt = new Map<string, number>();
  for (const box of bboxes) {
    cellIndexAt.set(`${box.row}:${box.col}`, box.cellIdx);
  }

  for (let r = 0; r < snapshot.rows; r += 1) {
    const rowCells = snapshot.cells[r] ?? [];
    for (let c = 0; c < snapshot.cols; c += 1) {
      const cellIdx = cellIndexAt.get(`${r}:${c}`);
      if (cellIdx === undefined) continue;
      const cell = rowCells[c];
      if (!cell) continue;

      const cellProps: Record<string, unknown> = {};
      const bg = normalizeSixHex(cell.bg);
      if (bg) {
        cellProps.fillType = 'solid';
        cellProps.fillColor = bg;
      }
      if (cell.isHeader) {
        cellProps.isHeader = true;
      }
      if (Object.keys(cellProps).length > 0) {
        rawDoc.setCellProperties(sec, tablePara, ci, cellIdx, JSON.stringify(cellProps));
      }

      const lines = cell.text.split(/\r?\n/);
      for (let p = 0; p < lines.length; p += 1) {
        if (p > 0) {
          const prevLen = lines[p - 1].length;
          rawDoc.splitParagraphInCell(sec, tablePara, ci, cellIdx, p - 1, prevLen);
        }
        if (cell.hAlign) {
          rawDoc.applyParaFormatInCell(
            sec,
            tablePara,
            ci,
            cellIdx,
            p,
            JSON.stringify({ alignment: cell.hAlign }),
          );
        }
        const line = lines[p];
        if (!line) continue;
        rawDoc.insertTextInCell(sec, tablePara, ci, cellIdx, p, 0, line);
        const charProps: Record<string, unknown> = {};
        if (cell.bold) charProps.bold = true;
        if (cell.italic) charProps.italic = true;
        if (cell.underline) charProps.underline = true;
        if (cell.strikethrough) charProps.strikethrough = true;
        const textColor = normalizeSixHex(cell.color);
        if (textColor) charProps.textColor = textColor;
        if (cell.fontSizePt && cell.fontSizePt > 0) {
          charProps.fontSize = Math.round(cell.fontSizePt * 100);
        }
        if (Object.keys(charProps).length > 0) {
          rawDoc.applyCharFormatInCell(
            sec,
            tablePara,
            ci,
            cellIdx,
            p,
            0,
            line.length,
            JSON.stringify(charProps),
          );
        }
      }
    }
  }

  return { ok: true, sec, paraIdx: tablePara, controlIdx: ci };
}

function resolveNativeDoc(target: unknown): TableNativeDoc | null {
  if (!target || typeof target !== 'object') return null;
  const candidate = target as {
    borrowDocumentHandle?: () => TableNativeDoc | null;
    doc?: TableNativeDoc | null;
  };
  const borrowed = typeof candidate.borrowDocumentHandle === 'function' ? candidate.borrowDocumentHandle() : null;
  const resolved = borrowed ?? candidate.doc ?? (target as TableNativeDoc);
  return typeof resolved?.createTable === 'function' ? resolved : null;
}

export function insertSheetTableIntoDocument(
  wasm: unknown,
  inputHandler: TableInputHandlerLike | null | undefined,
  snapshot: SheetTableSnapshot,
): { ok: boolean; paraIdx?: number; controlIdx?: number } {
  const pos: CursorPosLike =
    inputHandler?.getCursorPosition?.() ??
    inputHandler?.cursor?.getPosition?.() ??
    inputHandler?.getPosition?.() ??
    { sectionIndex: 0, paragraphIndex: 0, charOffset: 0 };

  let outcome: { ok: boolean; paraIdx?: number; controlIdx?: number } = { ok: false };

  if (inputHandler?.executeOperation) {
    inputHandler.executeOperation({
      kind: 'snapshot',
      operationType: 'createTable',
      operation: (opWasm) => {
        const rawDoc = resolveNativeDoc(opWasm) ?? resolveNativeDoc(wasm);
        if (!rawDoc) return pos;
        const res = writeSnapshotIntoDoc(rawDoc, pos, snapshot);
        outcome = { ok: res.ok, paraIdx: res.paraIdx, controlIdx: res.controlIdx };
        if (res.ok && res.paraIdx !== undefined) {
          const ci = res.controlIdx ?? 0;
          return {
            sectionIndex: res.sec,
            paragraphIndex: 0,
            charOffset: 0,
            parentParaIndex: res.paraIdx,
            controlIndex: ci,
            cellIndex: 0,
            cellParaIndex: 0,
            cellPath: [{ controlIndex: ci, cellIndex: 0, cellParaIndex: 0 }],
          };
        }
        return pos;
      },
    });
    return outcome;
  }

  const rawDoc = resolveNativeDoc(wasm);
  if (!rawDoc) return outcome;
  const res = writeSnapshotIntoDoc(rawDoc, pos, snapshot);
  return { ok: res.ok, paraIdx: res.paraIdx, controlIdx: res.controlIdx };
}
