import { describe, expect, it } from 'vitest';
import type { RangeCoord } from '../engine/cell-ref';
import { createSampleWorkbook } from '../engine/sample-workbooks';
import { sheetFromRows, workbookOf } from '../test-support/grid-fixtures';
import type { SheetSpeechLabels } from './sheet-speech';
import { collectSheetSpeechUnits } from './sheet-speech-source';

const ko: SheetSpeechLabels = { rowLabel: (n) => `${n}행`, headerLabel: '머리글', errorLabel: '오류' };

const rc = (startRow: number, startCol: number, endRow: number, endCol: number): RangeCoord => ({
  startRow,
  startCol,
  endRow,
  endCol,
});

const table = () =>
  workbookOf(
    sheetFromRows([
      ['품목', '수량', '금액'],
      ['사과', 3, 1200],
      ['배', 5, 2500],
      ['포도', 2, 8000],
    ]),
  );

describe('collectSheetSpeechUnits', () => {
  it('reads the whole table around a single selected cell, header sentence first', () => {
    const units = collectSheetSpeechUnits({
      workbook: table(),
      selection: { sheetIndex: 0, range: rc(2, 1, 2, 1) },
      scope: 'selection',
      labels: ko,
    });
    expect(units.map((u) => u.text)).toEqual([
      '머리글: 품목, 수량, 금액',
      '2행. 품목 사과, 수량 3, 금액 1200',
      '3행. 품목 배, 수량 5, 금액 2500',
      '4행. 품목 포도, 수량 2, 금액 8000',
    ]);
    expect(units[0]).toMatchObject({ row: 0, isHeader: true, sheetIndex: 0, col: 0, endCol: 2 });
    expect(units[2]).toMatchObject({ row: 2, isHeader: false });
  });

  it('reads only the selected rows but still names the columns with the table header', () => {
    const units = collectSheetSpeechUnits({
      workbook: table(),
      selection: { sheetIndex: 0, range: rc(2, 0, 3, 2) },
      scope: 'selection',
      labels: ko,
    });
    expect(units.map((u) => u.text)).toEqual(['3행. 품목 배, 수량 5, 금액 2500', '4행. 품목 포도, 수량 2, 금액 8000']);
    expect(units.map((u) => u.row)).toEqual([2, 3]);
    expect(units.every((u) => !u.isHeader)).toBe(true);
    expect(units[0].col).toBe(0);
    expect(units[0].endCol).toBe(2);
  });

  it('reads the used range for scope "sheet" regardless of the cursor, skipping a title row above the header', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    const selected = collectSheetSpeechUnits({
      workbook: wb,
      selection: { sheetIndex: 0, range: rc(0, 0, 0, 0) },
      scope: 'sheet',
      labels: ko,
    });
    const elsewhere = collectSheetSpeechUnits({
      workbook: wb,
      selection: { sheetIndex: 0, range: rc(5, 2, 5, 2) },
      scope: 'sheet',
      labels: ko,
    });
    expect(selected.length).toBeGreaterThan(3);
    expect(selected.map((u) => u.text)).toEqual(elsewhere.map((u) => u.text));
    expect(selected[0].isHeader).toBe(true);
    // the title row (A1) is not read as data
    expect(selected.some((u) => u.text.includes('분기별 제품 매출 현황'))).toBe(false);
    expect(selected.every((u) => u.row >= 1)).toBe(true);
  });

  it('applies the unit cap and returns [] for an empty sheet, an empty selection or an unknown sheet', () => {
    const wb = table();
    expect(
      collectSheetSpeechUnits({ workbook: wb, selection: { sheetIndex: 0, range: rc(0, 0, 3, 2) }, scope: 'selection', labels: ko, maxUnits: 2 }),
    ).toHaveLength(2);
    const empty = createSampleWorkbook('blank', 'ko');
    expect(collectSheetSpeechUnits({ workbook: empty, selection: { sheetIndex: 0, range: rc(0, 0, 0, 0) }, scope: 'sheet', labels: ko })).toEqual([]);
    expect(collectSheetSpeechUnits({ workbook: empty, selection: { sheetIndex: 0, range: rc(0, 0, 9, 9) }, scope: 'selection', labels: ko })).toEqual([]);
    expect(collectSheetSpeechUnits({ workbook: wb, selection: { sheetIndex: 9, range: rc(0, 0, 0, 0) }, scope: 'sheet', labels: ko })).toEqual([]);
  });

  it('speaks error values with the error label and leaves numbers as displayed', () => {
    const wb = workbookOf(sheetFromRows([['이름', '비율'], ['가', '=1/0'], ['나', 0.425]]));
    const units = collectSheetSpeechUnits({ workbook: wb, selection: { sheetIndex: 0, range: rc(0, 0, 2, 1) }, scope: 'selection', labels: ko });
    expect(units[1].text).toBe('2행. 이름 가, 비율 오류');
    expect(units[2].text).toContain('0.425');
  });
});
