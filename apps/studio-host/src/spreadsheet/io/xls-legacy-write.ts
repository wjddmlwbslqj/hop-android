import { writeOle2 } from '../../core/ole2-write';
import type { ConversionNotice } from '../../core/format-conversion';
import type { Workbook } from '../engine/workbook-model';
import { BOF_GLOBALS, REC } from './biff-records';
import { sanitizeExcelSheetName } from './xlsx-write';
import { ByteWriter, body, unicodeString } from './biff-writer';
import { noticesFromTally, tally, type XlsDropTally } from './xls-legacy-notices';
import { SstWriter } from './xls-legacy-sst-write';
import { XlsStyleWriter } from './xls-legacy-styles-write';
import { bofBody, writeXlsSheet, type SheetWriteEnv } from './xls-legacy-write-sheet';

const CODEPAGE_UTF16 = 1200;

export interface XlsWriteResult {
  bytes: Uint8Array;
  notices: ConversionNotice[];
}

function writeGlobals(wb: Workbook, env: SheetWriteEnv): { globals: ByteWriter; sheetPosFields: number[] } {
  const out = new ByteWriter();
  out.record(REC.BOF, bofBody(BOF_GLOBALS));
  out.record(REC.CODEPAGE, body().u16(CODEPAGE_UTF16));
  const active = Math.min(Math.max(0, wb.activeSheetIndex), wb.sheets.length - 1);
  out.record(REC.WINDOW1, body().u16(0).u16(0).u16(0x4000).u16(0x2000).u16(0x38).u16(active).u16(0).u16(1).u16(600));
  out.record(REC.DATEMODE, body().u16(0));
  env.styles.writeRecords(out);
  const sheetPosFields: number[] = [];
  const usedNames = new Set<string>();
  for (const [index, sheet] of wb.sheets.entries()) {
    sheetPosFields.push(out.length + 4);
    const name = unicodeString(sanitizeExcelSheetName(sheet.name, index + 1, usedNames), true).toBytes();
    out.record(REC.BOUNDSHEET, body().u32(0).u8(0).u8(0).bytes(name));
  }
  env.sst.write(out);
  out.record(REC.EOF);
  return { globals: out, sheetPosFields };
}

/** Workbook stream bytes (BIFF8) plus what could not be written. */
export function writeXlsWorkbookStream(wb: Workbook): { stream: Uint8Array; drops: XlsDropTally } {
  const drops: XlsDropTally = new Map();
  const env: SheetWriteEnv = { sst: new SstWriter(), styles: new XlsStyleWriter(), drops };
  tally(drops, 'names', wb.definedNames?.length ?? 0);
  const active = wb.activeSheetIndex;
  const sheets = wb.sheets.map((sheet, i) => writeXlsSheet(sheet, env, i === active));
  const { globals, sheetPosFields } = writeGlobals(wb, env);
  let offset = globals.length;
  sheetPosFields.forEach((field, i) => {
    globals.setU32At(field, offset);
    offset += sheets[i].byteLength;
  });
  for (const sheet of sheets) globals.bytes(sheet);
  return { stream: globals.toBytes(), drops };
}

/** Writes the workbook as a BIFF8 `.xls` (OLE2 container with a `Workbook` stream). Formulas are saved as their values. */
export function writeXls(wb: Workbook): XlsWriteResult {
  const { stream, drops } = writeXlsWorkbookStream(wb);
  return { bytes: writeOle2([{ name: 'Workbook', data: stream }]), notices: noticesFromTally(drops) };
}
