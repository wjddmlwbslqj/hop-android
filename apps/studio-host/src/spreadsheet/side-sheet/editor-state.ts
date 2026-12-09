/**
 * DOM-free state of the side sheet's embedded spreadsheet: a private one-sheet workbook limited to `bounds`,
 * selection, in-cell editing and an undo history whose entries carry the BOUNDS too (so undoing "-row" brings the
 * row and the grid size back). Everything the toolbar, formula bar, keypad, card view and clipboard do goes through
 * this class, which is what the unit tests cover.
 */
import { recalculateWorkbook } from '../engine/calc-engine';
import { normalizeRange, type RangeCoord } from '../engine/cell-ref';
import { autoFillRange } from '../engine/data-ops';
import { parseUserInput } from '../engine/number-format';
import {
  cellKey,
  clearRange,
  cloneWorkbook,
  getCell,
  mergeRange,
  parseCellKey,
  setCellStyle,
  unmergeRange,
  type CellStyle,
  type Workbook,
  type Worksheet,
} from '../engine/workbook-model';
import { clampDim, computeAutoSum, isSingleCell, type Bounds, type EditorLimits, type Pos } from './editor-math';

interface HistoryEntry {
  workbook: Workbook;
  bounds: Bounds;
}

export class SheetEditorState {
  workbook: Workbook;
  bounds: Bounds;
  limits: EditorLimits;
  active: Pos = { row: 0, col: 0 };
  anchor: Pos = { row: 0, col: 0 };
  editing = false;
  editText = '';
  private undoStack: HistoryEntry[] = [];
  private redoStack: HistoryEntry[] = [];

  constructor(workbook: Workbook, bounds: Bounds, limits: EditorLimits, private readonly historyLimit = 60) {
    this.workbook = workbook;
    this.bounds = { ...bounds };
    this.limits = { ...limits };
  }

  get sheet(): Worksheet {
    return this.workbook.sheets[0];
  }

  recalc(): void {
    recalculateWorkbook(this.workbook);
  }

  clamp(pos: Pos): Pos {
    return {
      row: Math.max(0, Math.min(this.bounds.rows - 1, pos.row)),
      col: Math.max(0, Math.min(this.bounds.cols - 1, pos.col)),
    };
  }

  range(): RangeCoord {
    return normalizeRange(this.clamp(this.active), this.clamp(this.anchor));
  }

  select(active: Pos, anchor: Pos): void {
    this.active = this.clamp(active);
    this.anchor = this.clamp(anchor);
  }

  move(dr: number, dc: number, extend: boolean): void {
    this.active = this.clamp({ row: this.active.row + dr, col: this.active.col + dc });
    if (!extend) this.anchor = { ...this.active };
  }

  /** Replace the content, clear history and selection (new session, retarget, size change in setup). */
  reset(workbook: Workbook, bounds: Bounds, limits?: EditorLimits): void {
    this.workbook = workbook;
    this.bounds = { ...bounds };
    if (limits) this.limits = { ...limits };
    this.undoStack = [];
    this.redoStack = [];
    this.active = { row: 0, col: 0 };
    this.anchor = { row: 0, col: 0 };
    this.editing = false;
    this.editText = '';
  }

  /** Swap the whole content as ONE undoable step (e.g. "change size" in table setup rebuilds the table). */
  replaceContent(workbook: Workbook, bounds: Bounds): void {
    this.checkpoint();
    this.workbook = workbook;
    this.bounds = { ...bounds };
    this.active = { row: 0, col: 0 };
    this.anchor = { row: 0, col: 0 };
    this.editing = false;
    this.editText = '';
  }

  // ---- history -------------------------------------------------------------------------------

  private entry(): HistoryEntry {
    return { workbook: cloneWorkbook(this.workbook), bounds: { ...this.bounds } };
  }

  /** Call BEFORE every mutation. */
  checkpoint(): void {
    this.undoStack.push(this.entry());
    if (this.undoStack.length > this.historyLimit) this.undoStack.shift();
    this.redoStack = [];
  }

  canUndo(): boolean {
    return this.undoStack.length > 0;
  }

  canRedo(): boolean {
    return this.redoStack.length > 0;
  }

  private restore(entry: HistoryEntry): void {
    this.workbook = entry.workbook;
    this.bounds = { ...entry.bounds };
    this.active = this.clamp(this.active);
    this.anchor = this.clamp(this.anchor);
    this.editing = false;
    this.editText = '';
  }

  undo(): boolean {
    const prev = this.undoStack.pop();
    if (!prev) return false;
    this.redoStack.push(this.entry());
    this.restore(prev);
    return true;
  }

  redo(): boolean {
    const next = this.redoStack.pop();
    if (!next) return false;
    this.undoStack.push(this.entry());
    this.restore(next);
    return true;
  }

  // ---- editing -------------------------------------------------------------------------------

  beginEdit(initial?: string): void {
    this.editing = true;
    this.editText = initial !== undefined ? initial : getCell(this.sheet, this.active.row, this.active.col)?.raw ?? '';
  }

  cancelEdit(): void {
    this.editing = false;
    this.editText = '';
  }

  /** Writes `raw` into one cell exactly like typing it (formula, number format inference, style kept). No history. */
  writeCell(row: number, col: number, raw: string): void {
    const sheet = this.sheet;
    const prev = getCell(sheet, row, col);
    const key = cellKey(row, col);
    if (raw === '' && !prev?.style && !prev?.note) {
      delete sheet.cells[key];
    } else if (raw.startsWith('=')) {
      sheet.cells[key] = { ...(prev ?? {}), raw, value: null };
    } else {
      const parsed = parseUserInput(raw);
      const style = parsed.inferredNumFmt && !prev?.style?.numFmt ? { ...(prev?.style ?? {}), numFmt: parsed.inferredNumFmt } : prev?.style;
      sheet.cells[key] = { raw, value: parsed.value, ...(style ? { style } : {}) };
    }
  }

  /** Cell edit that is one undo step (formula bar, grid, keypad, card view). */
  commitCell(row: number, col: number, raw: string): void {
    this.checkpoint();
    this.writeCell(row, col, raw);
  }

  /** Commits the in-progress edit into the active cell. Returns false when nothing was being edited. */
  commitEdit(dr = 0, dc = 0): boolean {
    if (!this.editing) return false;
    const target = this.clamp(this.active);
    const raw = this.editText;
    this.editing = false;
    this.editText = '';
    // Focusing the formula bar starts an "edit" without a change; do not create an undo step for it.
    if (raw !== (getCell(this.sheet, target.row, target.col)?.raw ?? '')) this.commitCell(target.row, target.col, raw);
    if (dr !== 0 || dc !== 0) this.move(dr, dc, false);
    return true;
  }

  clearSelection(): void {
    this.checkpoint();
    clearRange(this.sheet, this.range(), 'contents');
  }

  applyToSelection(fn: (sheet: Worksheet, row: number, col: number) => void): void {
    this.checkpoint();
    const rng = this.range();
    for (let r = rng.startRow; r <= rng.endRow; r += 1) {
      for (let c = rng.startCol; c <= rng.endCol; c += 1) fn(this.sheet, r, c);
    }
  }

  setStyle(patch: Partial<CellStyle>): void {
    this.applyToSelection((s, r, c) => setCellStyle(s, r, c, patch));
  }

  toggleStyle(flag: 'bold' | 'italic'): void {
    const current = Boolean(getCell(this.sheet, this.active.row, this.active.col)?.style?.[flag]);
    this.setStyle({ [flag]: !current });
  }

  toggleMerge(): void {
    this.checkpoint();
    const rng = this.range();
    if (isSingleCell(rng)) unmergeRange(this.sheet, rng);
    else mergeRange(this.sheet, rng);
  }

  /** AutoSum. Returns false when the user must type the range (caller starts editing "=SUM("). */
  autoSum(): boolean {
    const plan = computeAutoSum(this.sheet, this.range(), this.active, this.bounds);
    if (!plan) return false;
    this.checkpoint();
    this.sheet.cells[cellKey(plan.target.row, plan.target.col)] = {
      raw: `=SUM(${plan.range})`,
      value: null,
      style: { bold: true, hAlign: 'right' },
    };
    this.active = this.clamp(plan.target);
    this.anchor = { ...this.active };
    return true;
  }

  autoFill(source: RangeCoord, target: RangeCoord): void {
    this.checkpoint();
    const from = this.clamp({ row: target.startRow, col: target.startCol });
    const to = this.clamp({ row: target.endRow, col: target.endCol });
    const clamped: RangeCoord = { startRow: from.row, startCol: from.col, endRow: to.row, endCol: to.col };
    autoFillRange(this.sheet, source, clamped);
    this.anchor = { row: clamped.endRow, col: clamped.endCol };
  }

  // ---- size ----------------------------------------------------------------------------------

  /** Deletes cells and merges outside `bounds`; clamps the selection. */
  prune(): void {
    const sheet = this.sheet;
    for (const key of Object.keys(sheet.cells)) {
      const pos = parseCellKey(key);
      if (pos && (pos.row >= this.bounds.rows || pos.col >= this.bounds.cols)) delete sheet.cells[key];
    }
    sheet.merges = sheet.merges
      .map((m) => normalizeRange({ row: m.startRow, col: m.startCol }, { row: m.endRow, col: m.endCol }))
      .filter((m) => m.startRow < this.bounds.rows && m.startCol < this.bounds.cols)
      .map((m) => ({ ...m, endRow: Math.min(this.bounds.rows - 1, m.endRow), endCol: Math.min(this.bounds.cols - 1, m.endCol) }))
      .filter((m) => m.endRow > m.startRow || m.endCol > m.startCol);
    this.active = this.clamp(this.active);
    this.anchor = this.clamp(this.anchor);
  }

  /** +row / -row / +col / -col. Returns false when the size did not change (limit reached). */
  resize(dRows: number, dCols: number): boolean {
    const next = {
      rows: clampDim(this.bounds.rows + dRows, this.limits.maxRows),
      cols: clampDim(this.bounds.cols + dCols, this.limits.maxCols),
    };
    if (next.rows === this.bounds.rows && next.cols === this.bounds.cols) return false;
    this.checkpoint();
    this.bounds = next;
    this.prune();
    return true;
  }

  /** Pastes a text matrix at the active cell; grows the bounds up to the limits. Returns the cells written. */
  pasteMatrix(matrix: string[][]): number {
    if (matrix.length === 0) return 0;
    this.checkpoint();
    const width = Math.max(...matrix.map((line) => line.length));
    this.bounds = {
      rows: clampDim(Math.max(this.bounds.rows, this.active.row + matrix.length), this.limits.maxRows),
      cols: clampDim(Math.max(this.bounds.cols, this.active.col + width), this.limits.maxCols),
    };
    let written = 0;
    matrix.forEach((line, i) => {
      line.forEach((text, j) => {
        const row = this.active.row + i;
        const col = this.active.col + j;
        if (row >= this.bounds.rows || col >= this.bounds.cols) return;
        this.writeCell(row, col, text);
        written += 1;
      });
    });
    this.anchor = this.clamp({ row: this.active.row + matrix.length - 1, col: this.active.col + width - 1 });
    return written;
  }
}
