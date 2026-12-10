import { cellKey, type CellData, type CellValue, type Worksheet } from '../engine/workbook-model';
import { BOF_CHART, REC, decodeRk, errorFromBiff, f64, readRecordString, readRecords, u16, u32, type BiffRecord } from './biff-records';
import { tally, type XlsDropTally, type XlsNoticeKind } from './xls-legacy-notices';
import type { XlsStyleTable } from './xls-legacy-styles-read';

export interface SheetReadEnv {
  sst: string[];
  styles: XlsStyleTable;
  drops: XlsDropTally;
  usedXfs: Set<number>;
}

const UNSUPPORTED: ReadonlyMap<number, XlsNoticeKind> = new Map([
  [REC.NOTE, 'comments'],
  [REC.CONDFMT, 'conditionalFormats'],
  [REC.DVAL, 'validations'],
  [REC.HLINK, 'hyperlinks'],
  [REC.AUTOFILTERINFO, 'filters'],
]);

function textRaw(text: string): string {
  return text.startsWith('=') ? `'${text}` : text;
}

function rawOf(value: CellValue): string {
  if (value === null) return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (typeof value === 'number') return String(value);
  if (typeof value === 'string') return textRaw(value);
  return value.error;
}

function put(sheet: Worksheet, env: SheetReadEnv, d: Uint8Array, value: CellValue): void {
  putAt(sheet, env, u16(d, 0), u16(d, 2), u16(d, 4), value);
}

function putAt(sheet: Worksheet, env: SheetReadEnv, row: number, col: number, xf: number, value: CellValue): void {
  const style = env.styles.cellStyle(xf);
  env.usedXfs.add(xf);
  if (value === null && !style) return;
  const cell: CellData = { raw: rawOf(value), value };
  if (style) cell.style = style;
  sheet.cells[cellKey(row, col)] = cell;
}

const FORMULA_COMPANIONS = new Set<number>([REC.SHRFMLA, REC.ARRAY, REC.TABLE]);

/** The STRING record holding a text result follows its FORMULA, possibly after shared/array formula records. */
function stringResult(records: BiffRecord[], formulaIndex: number): string {
  for (let i = formulaIndex + 1; i < records.length; i += 1) {
    if (records[i].id === REC.STRING) return readRecordString(records[i].data, 0, false).text;
    if (!FORMULA_COMPANIONS.has(records[i].id)) break;
  }
  return '';
}

function formulaResult(records: BiffRecord[], index: number): CellValue {
  const d = records[index].data;
  if (u16(d, 12) !== 0xffff) return f64(d, 6);
  const kind = d[6];
  if (kind === 0) return stringResult(records, index);
  if (kind === 1) return d[8] !== 0;
  if (kind === 2) return { error: errorFromBiff(d[8]) };
  return null;
}

function readMulBlank(sheet: Worksheet, env: SheetReadEnv, d: Uint8Array): void {
  const row = u16(d, 0);
  const first = u16(d, 2);
  const count = (d.byteLength - 6) / 2;
  for (let i = 0; i < count; i += 1) putAt(sheet, env, row, first + i, u16(d, 4 + i * 2), null);
}

function readMulRk(sheet: Worksheet, env: SheetReadEnv, d: Uint8Array): void {
  const row = u16(d, 0);
  const first = u16(d, 2);
  const count = (d.byteLength - 6) / 6;
  for (let i = 0; i < count; i += 1) {
    putAt(sheet, env, row, first + i, u16(d, 4 + i * 6), decodeRk(u32(d, 6 + i * 6)));
  }
}

const OBJ_CHART = 0x05;
const OBJ_NOTE = 0x19;

/** Comments and embedded charts carry their own OBJ record; they are counted on their own. */
function isDrawingObject(d: Uint8Array): boolean {
  if (d.byteLength < 6 || u16(d, 0) !== 0x15) return false;
  const kind = u16(d, 4);
  return kind !== OBJ_CHART && kind !== OBJ_NOTE;
}

interface WindowState {
  frozen: boolean;
}

function readLayout(sheet: Worksheet, rec: BiffRecord, window: WindowState): void {
  const d = rec.data;
  if (rec.id === REC.COLINFO) {
    const px = Math.round((u16(d, 4) / 256) * 7 + 5);
    for (let c = u16(d, 0); c <= Math.min(u16(d, 2), 255); c += 1) sheet.colWidths[c] = px;
  } else if (rec.id === REC.ROW && (u32(d, 12) & 0x40) !== 0) {
    sheet.rowHeights[u16(d, 0)] = Math.round((u16(d, 6) & 0x7fff) / 15);
  } else if (rec.id === REC.MERGEDCELLS) {
    for (let i = 0; i < u16(d, 0); i += 1) {
      const o = 2 + i * 8;
      sheet.merges.push({ startRow: u16(d, o), endRow: u16(d, o + 2), startCol: u16(d, o + 4), endCol: u16(d, o + 6) });
    }
  } else if (rec.id === REC.WINDOW2) {
    sheet.showGridlines = (u16(d, 0) & 0x02) !== 0;
    window.frozen = (u16(d, 0) & 0x08) !== 0;
  } else if (rec.id === REC.PANE && window.frozen && (u16(d, 0) > 0 || u16(d, 2) > 0)) {
    sheet.freeze = { row: u16(d, 2), col: u16(d, 0) };
  }
}

function readCell(sheet: Worksheet, env: SheetReadEnv, records: BiffRecord[], index: number): boolean {
  const rec = records[index];
  const d = rec.data;
  switch (rec.id) {
    case REC.LABELSST: put(sheet, env, d, env.sst[u32(d, 6)] ?? ''); return true;
    case REC.LABEL: put(sheet, env, d, readRecordString(d, 6, false).text); return true;
    case REC.NUMBER: put(sheet, env, d, f64(d, 6)); return true;
    case REC.RK: put(sheet, env, d, decodeRk(u32(d, 6))); return true;
    case REC.MULRK: readMulRk(sheet, env, d); return true;
    case REC.BLANK: put(sheet, env, d, null); return true;
    case REC.MULBLANK: readMulBlank(sheet, env, d); return true;
    case REC.BOOLERR: put(sheet, env, d, d[7] ? { error: errorFromBiff(d[6]) } : d[6] !== 0); return true;
    case REC.FORMULA:
      put(sheet, env, d, formulaResult(records, index));
      tally(env.drops, 'formulas');
      return true;
    default: return false;
  }
}

/** Fills `sheet` from the worksheet substream at `offset` of the Workbook stream. */
export function readXlsSheet(stream: Uint8Array, offset: number, sheet: Worksheet, env: SheetReadEnv): void {
  const records = readRecords(stream, offset);
  let depth = 0;
  const window: WindowState = { frozen: false };
  for (let i = 0; i < records.length; i += 1) {
    const rec = records[i];
    if (rec.id === REC.BOF) {
      depth += 1;
      if (depth > 1 && u16(rec.data, 2) === BOF_CHART) tally(env.drops, 'charts');
      continue;
    }
    if (rec.id === REC.EOF) {
      depth -= 1;
      if (depth <= 0) return;
      continue;
    }
    if (depth > 1) continue;
    if (readCell(sheet, env, records, i)) continue;
    if (rec.id === REC.OBJ && isDrawingObject(rec.data)) tally(env.drops, 'drawings');
    const unsupported = UNSUPPORTED.get(rec.id);
    if (unsupported) tally(env.drops, unsupported);
    else readLayout(sheet, rec, window);
  }
}
