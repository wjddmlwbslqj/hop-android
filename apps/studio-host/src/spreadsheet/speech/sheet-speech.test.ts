import { describe, expect, it } from 'vitest';
import type { RangeCoord } from '../engine/cell-ref';
import { createSampleWorkbook } from '../engine/sample-workbooks';
import { createEmptySheet } from '../engine/workbook-model';
import { sheetFromRows, workbookOf } from '../test-support/grid-fixtures';
import type { TableSnapshot } from '../transfer/types';
import { buildSelectionSpeech } from './sheet-speech-selection';
import {
  buildSheetSpeechUnits,
  buildSpeechUnits,
  cleanSpeechText,
  splitSpeechText,
  type SheetSpeechLabels,
} from './sheet-speech';

const ko: SheetSpeechLabels = { rowLabel: (n) => `${n}행`, headerLabel: '머리글', errorLabel: '오류' };
const en: SheetSpeechLabels = { rowLabel: (n) => `Row ${n}`, headerLabel: 'Header' };

const rc = (startRow: number, startCol: number, endRow: number, endCol: number): RangeCoord => ({
  startRow,
  startCol,
  endRow,
  endCol,
});

function snap(rows: string[][], extra: Partial<TableSnapshot> = {}): TableSnapshot {
  return { rows: rows.length, cols: rows[0]?.length ?? 0, cells: rows.map((r) => r.map((text) => ({ text }))), ...extra };
}

describe('buildSheetSpeechUnits', () => {
  const table = snap([
    ['품목', '1분기', '2분기'],
    ['알파', '₩1,840,000', '2023-03-15'],
    ['베타', '42.5%', '-3'],
  ]);

  it('reads a header sentence then "header value" pairs per row, exactly as displayed', () => {
    expect(buildSheetSpeechUnits(table, { labels: ko, headerRow: true })).toEqual([
      '머리글: 품목, 1분기, 2분기',
      '2행. 품목 알파, 1분기 ₩1,840,000, 2분기 2023-03-15',
      '3행. 품목 베타, 1분기 42.5%, 2분기 -3',
    ]);
    expect(buildSheetSpeechUnits(table, { labels: en, headerRow: true, announceHeader: false })).toEqual([
      'Row 2. 품목 알파, 1분기 ₩1,840,000, 2분기 2023-03-15',
      'Row 3. 품목 베타, 1분기 42.5%, 2분기 -3',
    ]);
  });

  it('reads values only without a header row and can drop the row label', () => {
    expect(buildSheetSpeechUnits(table, { labels: en, headerRow: false, includeRowLabel: false })).toEqual([
      '품목, 1분기, 2분기',
      '알파, ₩1,840,000, 2023-03-15',
      '베타, 42.5%, -3',
    ]);
    expect(buildSheetSpeechUnits(table, { labels: en, headerRow: false })[1]).toBe('Row 2. 알파, ₩1,840,000, 2023-03-15');
  });

  it('keeps blank header cells in place, skips empty cells and empty rows, honours custom joiners', () => {
    const t = snap([
      ['', 'Q1', ''],
      ['x', '', '5'],
      ['', '', ''],
      ['y', '7', ''],
    ]);
    const units = buildSheetSpeechUnits(t, {
      labels: { ...en, pairJoiner: ' = ', listSeparator: '; ' },
      headerRow: true,
    });
    expect(units).toEqual(['Header: Q1', 'Row 2. x; 5', 'Row 4. y; Q1 = 7']);
  });

  it('numbers rows by their sheet row when rows were skipped, and reports anchors', () => {
    const t = snap([['h', 'v'], ['a', '1'], ['b', '2']], { sourceRows: [1, 4, 9] });
    const units = buildSpeechUnits(t, { labels: en, headerRow: true });
    expect(units.map((u) => u.text)).toEqual(['Header: h, v', 'Row 5. h a, v 1', 'Row 10. h b, v 2']);
    expect(units.map((u) => [u.rowIndex, u.sheetRow, u.isHeader])).toEqual([[0, 1, true], [1, 4, false], [2, 9, false]]);
  });

  it('speaks error values with the supplied word, otherwise as displayed; strips control characters and newlines', () => {
    const t = snap([['a', 'b'], ['#DIV/0!', '#N/A'], ['line1\nline2\t\u0007x', '#custom']]);
    expect(buildSheetSpeechUnits(t, { labels: ko, headerRow: false, includeRowLabel: false })).toEqual([
      'a, b',
      '오류, 오류',
      'line1 line2 x, #custom',
    ]);
    expect(buildSheetSpeechUnits(t, { labels: en, headerRow: false, includeRowLabel: false })[1]).toBe('#DIV/0!, #N/A');
    expect(cleanSpeechText('  a \n\n b\u0000 ')).toBe('a b');
  });

  it('handles empty and tiny snapshots', () => {
    expect(buildSheetSpeechUnits(snap([]), { labels: en, headerRow: true })).toEqual([]);
    expect(buildSheetSpeechUnits(snap([['', '']]), { labels: en, headerRow: false })).toEqual([]);
    expect(buildSheetSpeechUnits(snap([['only']]), { labels: en, headerRow: true })).toEqual(['Header: only']);
    expect(buildSheetSpeechUnits(snap([['only']]), { labels: en, headerRow: false })).toEqual(['Row 1. only']);
  });

  it('caps the number of units and splits very long rows into sentence-sized utterances', () => {
    const many = snap(Array.from({ length: 50 }, (_, i) => [`k${i}`, `${i}`]));
    expect(buildSheetSpeechUnits(many, { labels: en, headerRow: false, maxUnits: 7 })).toHaveLength(7);

    const wide = snap([Array.from({ length: 40 }, (_, i) => `열${i}`), Array.from({ length: 40 }, (_, i) => `값${i}`)]);
    const units = buildSheetSpeechUnits(wide, { labels: ko, headerRow: true, maxUnitChars: 60 });
    expect(units.length).toBeGreaterThan(4);
    for (const text of units) expect([...text].length).toBeLessThanOrEqual(60);
    const joined = units.join(' ');
    expect(joined).toContain('열0 값0');
    expect(joined).toContain('열39 값39');
  });
});

describe('splitSpeechText', () => {
  it('splits at separators, then spaces, then by length, never producing empty parts', () => {
    expect(splitSpeechText('', 50)).toEqual([]);
    expect(splitSpeechText('short', 50)).toEqual(['short']);
    expect(splitSpeechText('a, b, c, d', 20)).toEqual(['a, b, c, d']);
    const parts = splitSpeechText('alpha beta gamma delta epsilon zeta eta theta iota kappa', 20);
    expect(parts.every((p) => p !== '' && [...p].length <= 20)).toBe(true);
    expect(parts.join(' ').replace(/\s+/g, ' ')).toBe('alpha beta gamma delta epsilon zeta eta theta iota kappa');
    const noSpaces = splitSpeechText('가'.repeat(100), 30);
    expect(noSpaces.map((p) => [...p].length)).toEqual([30, 30, 30, 10]);
    const emoji = splitSpeechText('😀'.repeat(25), 20);
    expect(emoji.join('')).toBe('😀'.repeat(25));
  });
});

describe('buildSelectionSpeech on the sales sample', () => {
  const wb = createSampleWorkbook('sales', 'ko');
  const text = (range: RangeCoord) => buildSelectionSpeech(wb, { range }, ko).units.map((u) => u.text);

  it('a single cell reads its whole table: title skipped, header announced, numbered by sheet row', () => {
    const result = buildSelectionSpeech(wb, { range: rc(3, 2, 3, 2) }, ko);
    expect(result.usedHeaders).toBe(true);
    const lines = result.units.map((u) => u.text);
    expect(lines[0]).toBe('머리글: 품목, 1분기, 2분기, 3분기, 4분기, 연간 합계');
    expect(lines[1]).toBe('3행. 품목 알파 프로, 1분기 ₩1,840,000, 2분기 ₩2,150,000, 3분기 ₩2,490,000, 4분기 ₩2,830,000, 연간 합계 ₩9,310,000');
    expect(lines).toHaveLength(1 + 6);
    expect(result.units[1]).toMatchObject({ sheetRow: 2, rowIndex: 1, isHeader: false });
    expect(lines.join(' ')).not.toContain('분기별 제품 매출 현황');
  });

  it('a block below the header still uses the table headers, without repeating the header sentence', () => {
    const lines = text(rc(3, 0, 4, 2)); // A4:C5
    expect(lines).toEqual([
      '4행. 품목 클라우드 팩, 1분기 ₩1,260,000, 2분기 ₩1,520,000',
      '5행. 품목 스튜디오 에디션, 1분기 ₩980,000, 2분기 ₩1,140,000',
    ]);
  });

  it('a block that includes the header row announces it', () => {
    const lines = text(rc(1, 0, 2, 1)); // A2:B3
    expect(lines).toEqual(['머리글: 품목, 1분기', '3행. 품목 알파 프로, 1분기 ₩1,840,000']);
  });

  it('blocks outside any text header fall back to plain values; empty selections give nothing', () => {
    const plain = workbookOf(sheetFromRows([[1, 2], [3, 4]]));
    expect(buildSelectionSpeech(plain, { range: rc(1, 0, 1, 1) }, en).units.map((u) => u.text)).toEqual(['Row 2. 3, 4']);
    const empty = workbookOf(createEmptySheet('E', 'e'));
    expect(buildSelectionSpeech(empty, { range: rc(0, 0, 3, 3) }, en)).toEqual({ units: [], usedHeaders: false });
    expect(buildSelectionSpeech(wb, { sheetIndex: 7, range: rc(0, 0, 0, 0) }, en).units).toEqual([]);
  });

  it('skips filter-hidden rows and honours the unit cap', () => {
    const sheet = sheetFromRows([['name', 'n'], ['a', 1], ['b', 2], ['c', 3]]);
    sheet.filter = { range: rc(0, 0, 3, 1), columns: { 0: ['a', 'c'] } };
    const filtered = workbookOf(sheet);
    expect(buildSelectionSpeech(filtered, { range: rc(0, 0, 0, 0) }, en).units.map((u) => u.text)).toEqual([
      'Header: name, n',
      'Row 2. name a, n 1',
      'Row 4. name c, n 3',
    ]);
    expect(buildSelectionSpeech(filtered, { range: rc(0, 0, 0, 0) }, en, { maxUnits: 2 }).units).toHaveLength(2);
  });
});
