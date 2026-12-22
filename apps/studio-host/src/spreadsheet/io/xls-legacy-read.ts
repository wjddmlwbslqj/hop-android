import { findOleStream, parseOleDirectory } from '../../core/ole2';
import type { ConversionNotice } from '../../core/format-conversion';
import { createEmptySheet, createWorkbook, type Workbook } from '../engine/workbook-model';
import { ContinuedReader, REC, readRecordString, readRecords, u16, u32, type BiffRecord } from './biff-records';
import { noticesFromTally, tally, type XlsDropTally } from './xls-legacy-notices';
import { readXlsSheet, type SheetReadEnv } from './xls-legacy-read-sheet';
import { XlsStyleTable } from './xls-legacy-styles-read';

const BIFF8_VERSION = 0x0600;
const SHEET_WORKSHEET = 0;
const SHEET_CHART = 2;

export class XlsReadError extends Error {
  constructor(readonly reason: 'notXls' | 'encrypted' | 'unsupportedVersion') {
    super(`xls: ${reason}`);
  }
}

export interface XlsReadResult {
  workbook: Workbook;
  notices: ConversionNotice[];
}

interface SheetEntry {
  name: string;
  offset: number;
}

/** Workbook stream of an OLE2 `.xls` (BIFF8 `Workbook`, or `Book` of older files), or null. */
export function findXlsWorkbookStream(bytes: Uint8Array): Uint8Array | null {
  const ole = parseOleDirectory(bytes);
  if (!ole) return null;
  return findOleStream(ole, 'Workbook') ?? findOleStream(ole, 'Book');
}

export function isXlsOle2Bytes(bytes: Uint8Array): boolean {
  return findXlsWorkbookStream(bytes) !== null;
}

function readSst(first: BiffRecord, following: BiffRecord[]): string[] {
  const chunks = [first.data.subarray(8)];
  for (const rec of following) {
    if (rec.id !== REC.CONTINUE) break;
    chunks.push(rec.data);
  }
  const reader = new ContinuedReader(chunks);
  const unique = u32(first.data, 4);
  const out: string[] = [];
  while (out.length < unique && !reader.done()) out.push(reader.unicodeString());
  return out;
}

function readBoundSheet(d: Uint8Array, drops: XlsDropTally): SheetEntry | null {
  const kind = d[5];
  if (kind === SHEET_CHART) tally(drops, 'charts');
  if (kind !== SHEET_WORKSHEET) {
    if (kind !== SHEET_CHART) tally(drops, 'macros');
    return null;
  }
  if ((d[4] & 0x03) !== 0) tally(drops, 'hiddenSheets');
  return { name: readRecordString(d, 6, true).text, offset: u32(d, 0) };
}

interface Globals {
  sheets: SheetEntry[];
  sst: string[];
  styles: XlsStyleTable;
}

function readGlobals(records: BiffRecord[], drops: XlsDropTally): Globals {
  const g: Globals = { sheets: [], sst: [], styles: new XlsStyleTable() };
  if (records[0]?.id !== REC.BOF) throw new XlsReadError('notXls');
  if (u16(records[0].data, 0) !== BIFF8_VERSION) throw new XlsReadError('unsupportedVersion');
  for (let i = 1; i < records.length && records[i].id !== REC.EOF; i += 1) {
    const { id, data } = records[i];
    if (id === REC.FILEPASS) throw new XlsReadError('encrypted');
    if (id === REC.FONT) g.styles.addFont(data);
    else if (id === REC.FORMAT) g.styles.addFormat(data);
    else if (id === REC.XF) g.styles.addXf(data);
    else if (id === REC.SST) g.sst = readSst(records[i], records.slice(i + 1));
    else if (id === REC.NAME) tally(drops, 'names');
    else if (id === REC.DATEMODE && u16(data, 0) === 1) tally(drops, 'dates1904');
    else if (id === REC.BOUNDSHEET) {
      const entry = readBoundSheet(data, drops);
      if (entry) g.sheets.push(entry);
    }
  }
  return g;
}

/** Reads a BIFF8 `.xls` into a workbook: values, basic fonts/alignment/number formats, widths, merges, freeze panes. */
export function readXls(bytes: Uint8Array, fileName: string): XlsReadResult {
  const stream = findXlsWorkbookStream(bytes);
  if (!stream) throw new XlsReadError('notXls');
  const drops: XlsDropTally = new Map();
  const globals = readGlobals(readRecords(stream), drops);
  const env: SheetReadEnv = { sst: globals.sst, styles: globals.styles, drops, usedXfs: new Set() };
  const sheets = globals.sheets.map((entry, index) => {
    const sheet = createEmptySheet(entry.name || `Sheet${index + 1}`, `sheet-${index + 1}`);
    readXlsSheet(stream, entry.offset, sheet, env);
    return sheet;
  });
  const lostFormatting = [...env.usedXfs].filter((xf) => globals.styles.xfs[xf]?.dropsFormatting).length;
  if (lostFormatting > 0) tally(drops, 'formatting', lostFormatting);
  return { workbook: createWorkbook(fileName, sheets), notices: noticesFromTally(drops) };
}
