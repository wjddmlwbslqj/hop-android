import { describe, expect, it } from 'vitest';
import { writeOle2 } from '../../core/ole2-write';
import { getCell } from '../engine/workbook-model';
import { BOF_GLOBALS, BOF_WORKSHEET, REC } from './biff-records';
import { ByteWriter, body, unicodeString } from './biff-writer';
import { XlsReadError, readXls } from './xls-legacy-read';

const bof = (kind: number): ByteWriter => body().u16(0x0600).u16(kind).u16(0).u16(0).u32(0).u32(0);

function font(bold: boolean): ByteWriter {
  return body().u16(200).u16(0).u16(0x7fff).u16(bold ? 700 : 400).u16(0).u8(0).u8(0).u8(0).u8(0)
    .bytes(unicodeString('Arial', true).toBytes());
}

function xf(fontIndex: number, fmt: number, fill: boolean): ByteWriter {
  return body().u16(fontIndex).u16(fmt).u16(0x0001).u8(0x20).u8(0).u8(0).u8(0).u32(0).u32(fill ? 1 << 26 : 0).u16(0x20c0);
}

/** RK with the integer flag: value << 2 | 2, plus 1 for "divide by 100". */
const rkInt = (value: number, centi = false): number => ((value << 2) | 2 | (centi ? 1 : 0)) >>> 0;

function sheetStream(): ByteWriter {
  const s = new ByteWriter();
  s.record(REC.BOF, bof(BOF_WORKSHEET));
  s.record(REC.RK, body().u16(0).u16(0).u16(0).u32(rkInt(7)));
  s.record(REC.RK, body().u16(0).u16(1).u16(1).u32(rkInt(1234, true)));
  s.record(REC.MULRK, body().u16(1).u16(0).u16(0).u32(rkInt(1)).u16(0).u32(rkInt(2)).u16(1));
  s.record(REC.LABEL, body().u16(2).u16(0).u16(0).bytes(unicodeString('라벨', false).toBytes()));
  const stringResult = body().u16(3).u16(0).u16(0).u8(0).u8(0).u8(0).u8(0).u8(0).u8(0).u16(0xffff).u16(0).u32(0).u16(0);
  s.record(REC.FORMULA, stringResult);
  s.record(REC.SHRFMLA, body().u16(3).u16(3).u8(0).u8(0).u16(0).u16(0));
  s.record(REC.STRING, unicodeString('공유 수식 결과', false));
  s.record(REC.FORMULA, body().u16(3).u16(1).u16(0).f64(42.5).u16(0).u32(0).u16(0));
  s.record(REC.BLANK, body().u16(4).u16(0).u16(2));
  s.record(REC.MULBLANK, body().u16(5).u16(0).u16(2).u16(1).u16(1));
  s.record(REC.NOTE, body().u16(0).u16(0).u16(0).u16(1));
  s.record(REC.WINDOW2, body().u16(0x06b6).u16(0).u16(0).u32(64).u16(0).u16(0).u32(0));
  s.record(REC.PANE, body().u16(2000).u16(3000).u16(10).u16(5).u8(3).u8(0));
  s.record(REC.EOF);
  return s;
}

function foreignXls(): Uint8Array {
  const g = new ByteWriter();
  g.record(REC.BOF, bof(BOF_GLOBALS));
  for (const bold of [false, false, false, false, true]) g.record(REC.FONT, font(bold));
  g.record(REC.XF, xf(0, 0, false));
  g.record(REC.XF, xf(5, 10, false));
  g.record(REC.XF, xf(0, 0, true));
  const posField = g.length + 4;
  g.record(REC.BOUNDSHEET, body().u32(0).u8(0).u8(0).bytes(unicodeString('외부', true).toBytes()));
  g.record(REC.EOF);
  g.setU32At(posField, g.length);
  g.bytes(sheetStream().toBytes());
  return writeOle2([{ name: 'Workbook', data: g.toBytes() }]);
}

describe('BIFF8 reader on records HOP does not write', () => {
  const { workbook, notices } = readXls(foreignXls(), 'foreign.xls');
  const sheet = workbook.sheets[0];

  it('decodes RK, MULRK, LABEL and formula results behind SHRFMLA', () => {
    expect(sheet.name).toBe('외부');
    expect(getCell(sheet, 0, 0)?.value).toBe(7);
    expect(getCell(sheet, 0, 1)).toMatchObject({ value: 12.34, style: { bold: true, numFmt: '0.00%' } });
    expect([getCell(sheet, 1, 0)?.value, getCell(sheet, 1, 1)?.value]).toEqual([1, 2]);
    expect(getCell(sheet, 2, 0)?.value).toBe('라벨');
    expect(getCell(sheet, 3, 0)?.value).toBe('공유 수식 결과');
    expect(getCell(sheet, 3, 1)?.value).toBe(42.5);
  });

  it('keeps styled blanks, ignores split (non-frozen) panes and lists what was lost', () => {
    expect(getCell(sheet, 4, 0)).toBeUndefined();
    expect(getCell(sheet, 5, 1)).toMatchObject({ raw: '', value: null, style: { bold: true } });
    expect(sheet.freeze).toBeUndefined();
    expect(notices).toEqual([
      { key: 'hop.xlsLegacy.formulasAsValues', params: { count: 2 } },
      { key: 'hop.xlsLegacy.commentsDropped', params: { count: 1 } },
      { key: 'hop.xlsLegacy.formattingDropped', params: { count: 1 } },
    ]);
  });

  it('rejects files that are not OLE2 BIFF8 workbooks', () => {
    expect(() => readXls(new Uint8Array(1024), 'x.xls')).toThrow(XlsReadError);
  });
});
