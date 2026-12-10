import { isCellError, parseCellKey, type CellData, type Worksheet } from '../engine/workbook-model';
import { BOF_WORKSHEET, REC, errorToBiff } from './biff-records';
import { ByteWriter, body } from './biff-writer';
import { tally, type XlsDropTally } from './xls-legacy-notices';
import type { SstWriter } from './xls-legacy-sst-write';
import { styleLosesFormatting, type XlsStyleWriter } from './xls-legacy-styles-write';

export const XLS_MAX_ROWS = 65536;
export const XLS_MAX_COLS = 256;
const MAX_TEXT = 32767;
const MERGES_PER_RECORD = 1026;

export interface SheetWriteEnv {
  sst: SstWriter;
  styles: XlsStyleWriter;
  drops: XlsDropTally;
}

export function bofBody(kind: number): ByteWriter {
  return body().u16(0x0600).u16(kind).u16(0x0dbb).u16(0x07cc).u32(0x41).u32(0x06);
}

interface PlacedCell {
  row: number;
  col: number;
  cell: CellData;
}

function placedCells(sheet: Worksheet, drops: XlsDropTally): PlacedCell[] {
  const out: PlacedCell[] = [];
  for (const [key, cell] of Object.entries(sheet.cells)) {
    const pos = parseCellKey(key);
    if (!pos) continue;
    if (pos.row >= XLS_MAX_ROWS || pos.col >= XLS_MAX_COLS) tally(drops, 'clippedCells');
    else out.push({ ...pos, cell });
  }
  return out.sort((a, b) => a.row - b.row || a.col - b.col);
}

function writeCell(out: ByteWriter, env: SheetWriteEnv, { row, col, cell }: PlacedCell): void {
  if (cell.raw.startsWith('=')) tally(env.drops, 'formulas');
  if (cell.note) tally(env.drops, 'comments');
  if (styleLosesFormatting(cell.style)) tally(env.drops, 'formatting');
  const xf = env.styles.xfFor(cell.style);
  const head = body().u16(row).u16(col).u16(xf);
  const value = cell.value;
  if (typeof value === 'number' && Number.isFinite(value)) {
    out.record(REC.NUMBER, head.f64(value));
  } else if (typeof value === 'number') {
    out.record(REC.BOOLERR, head.u8(errorToBiff('#NUM!')).u8(1));
  } else if (typeof value === 'boolean') {
    out.record(REC.BOOLERR, head.u8(value ? 1 : 0).u8(0));
  } else if (isCellError(value)) {
    out.record(REC.BOOLERR, head.u8(errorToBiff(value.error)).u8(1));
  } else if (typeof value === 'string' && value !== '') {
    if (value.length > MAX_TEXT) tally(env.drops, 'clippedText');
    out.record(REC.LABELSST, head.u32(env.sst.add(value.slice(0, MAX_TEXT))));
  } else if (cell.style) {
    out.record(REC.BLANK, head);
  }
}

function writeColumns(out: ByteWriter, sheet: Worksheet): void {
  for (const [col, px] of Object.entries(sheet.colWidths)) {
    const c = Number(col);
    if (c >= XLS_MAX_COLS) continue;
    const width = Math.max(0, Math.min(0xffff, Math.round(((px - 5) / 7) * 256)));
    out.record(REC.COLINFO, body().u16(c).u16(c).u16(width).u16(15).u16(0).u16(0));
  }
}

function writeRows(out: ByteWriter, sheet: Worksheet): void {
  for (const [row, px] of Object.entries(sheet.rowHeights)) {
    const r = Number(row);
    if (r >= XLS_MAX_ROWS) continue;
    const twips = Math.min(0x7fff, Math.round(px * 15));
    out.record(REC.ROW, body().u16(r).u16(0).u16(0).u16(twips).u16(0).u16(0).u32(0x0100 | 0x40 | (15 << 16)));
  }
}

function writeWindow(out: ByteWriter, sheet: Worksheet, selected: boolean): void {
  const freeze = sheet.freeze && (sheet.freeze.row > 0 || sheet.freeze.col > 0) ? sheet.freeze : null;
  const flags = (sheet.showGridlines ? 0x02 : 0) | 0x04 | 0x10 | 0x20 | 0x80 | (selected ? 0x600 : 0) | (freeze ? 0x108 : 0);
  out.record(REC.WINDOW2, body().u16(flags).u16(0).u16(0).u32(64).u16(0).u16(0).u32(0));
  if (!freeze) return;
  const pane = freeze.row > 0 && freeze.col > 0 ? 0 : freeze.row > 0 ? 2 : 1;
  out.record(REC.PANE, body().u16(freeze.col).u16(freeze.row).u16(freeze.row).u16(freeze.col).u8(pane).u8(0));
}

function writeMerges(out: ByteWriter, sheet: Worksheet): void {
  const merges = sheet.merges.filter((m) => m.endRow < XLS_MAX_ROWS && m.endCol < XLS_MAX_COLS);
  for (let i = 0; i < merges.length; i += MERGES_PER_RECORD) {
    const chunk = merges.slice(i, i + MERGES_PER_RECORD);
    const b = body().u16(chunk.length);
    for (const m of chunk) b.u16(m.startRow).u16(m.endRow).u16(m.startCol).u16(m.endCol);
    out.record(REC.MERGEDCELLS, b);
  }
}

function tallySheetFeatures(sheet: Worksheet, drops: XlsDropTally): void {
  tally(drops, 'charts', sheet.charts.length);
  tally(drops, 'conditionalFormats', sheet.conditionalRules.length);
  tally(drops, 'validations', sheet.validations?.length ?? 0);
  if (sheet.filter) tally(drops, 'filters');
}

/** One worksheet substream (BOF .. EOF): values, basic styles, widths, heights, merges, freeze pane. */
export function writeXlsSheet(sheet: Worksheet, env: SheetWriteEnv, selected: boolean): Uint8Array {
  const out = new ByteWriter();
  const cells = placedCells(sheet, env.drops);
  tallySheetFeatures(sheet, env.drops);
  out.record(REC.BOF, bofBody(BOF_WORKSHEET));
  writeColumns(out, sheet);
  const lastRow = cells.reduce((m, c) => Math.max(m, c.row + 1), 0);
  const lastCol = cells.reduce((m, c) => Math.max(m, c.col + 1), 0);
  out.record(REC.DIMENSIONS, body().u32(0).u32(lastRow).u16(0).u16(lastCol).u16(0));
  writeRows(out, sheet);
  for (const cell of cells) writeCell(out, env, cell);
  writeWindow(out, sheet, selected);
  writeMerges(out, sheet);
  out.record(REC.EOF);
  return out.toBytes();
}
