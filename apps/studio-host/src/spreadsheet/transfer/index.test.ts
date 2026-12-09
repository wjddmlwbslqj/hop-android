import { describe, expect, it } from 'vitest';
import { createSampleWorkbook } from '../engine/sample-workbooks';
import { cloneWorkbook } from '../engine/workbook-model';
import * as barrel from './index';

const labels = { rowLabel: (n: number) => `${n}행`, headerLabel: '머리글' };

describe('spreadsheet/transfer barrel', () => {
  it('exposes the documented surface', () => {
    for (const name of [
      'getSheetTableForTransfer', 'snapshotRangeForTransfer', 'snapshotToStringRows',
      'detectCurrentRegion', 'expandToRegion', 'trimTitleRows', 'getUsedRange', 'isSingleCell', 'limitRange',
      'findMatches', 'nextMatchIndex', 'replaceOne', 'replaceAll', 'replaceInText',
      'buildSheetPrintHtml', 'buildSheetPrintDocument', 'planSheetPrint', 'paginateRows',
      'computeWorkbookStats', 'computeSelectionStats',
      'buildSheetSpeechUnits', 'buildSelectionSpeech',
    ] as const) {
      expect(typeof (barrel as Record<string, unknown>)[name], name).toBe('function');
    }
  });

  it('keeps the workbook untouched across the whole read-only pipeline (sheet -> slide/doc/print/speech/stats)', () => {
    const wb = createSampleWorkbook('sales', 'ko');
    const before = cloneWorkbook(wb);
    const sel = { range: { startRow: 3, startCol: 2, endRow: 3, endCol: 2 } };

    const table = barrel.getSheetTableForTransfer(wb, sel)!;
    expect(table.rangeLabel).toBe('A2:F8');
    const html = barrel.buildSheetPrintHtml(table.snapshot, { title: wb.title });
    expect(html).toContain('<table');
    const speech = barrel.buildSelectionSpeech(wb, sel, labels);
    expect(speech.units.length).toBe(7);
    expect(barrel.computeWorkbookStats(wb).charts).toBe(1);
    expect(barrel.computeSelectionStats(wb, table.range).count).toBeGreaterThan(30);
    expect(barrel.findMatches(wb, 'all', '매출').matches.length).toBeGreaterThan(0);
    expect(barrel.replaceAll(wb, 'all', '매출', '판매').edits.length).toBeGreaterThan(0);

    expect(wb).toEqual(before);
  });
});
