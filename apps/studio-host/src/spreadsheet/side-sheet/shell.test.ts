import { describe, expect, it } from 'vitest';
import { parsePastedMatrix, selectionToTsv, MAX_PASTE_CELLS } from './editor-clipboard';
import { paneHandlesKey } from './shell';
import { cellKey, createEmptySheet } from '../engine/workbook-model';

describe('paneHandlesKey', () => {
  it.each([
    [{ key: 'z', ctrlKey: true }, true],
    [{ key: 'Z', ctrlKey: true, shiftKey: true }, true],
    [{ key: 'y', metaKey: true }, true],
    [{ key: 'a', ctrlKey: true }, true],
    [{ key: 'c', ctrlKey: true }, true],
    [{ key: 'x', metaKey: true }, true],
    [{ key: 'v', ctrlKey: true }, true],
    [{ key: 'Delete' }, true],
    [{ key: 'Backspace' }, true],
    [{ key: 'ArrowDown' }, true],
    [{ key: 'Enter' }, true],
    [{ key: 'Tab' }, true],
    [{ key: 'Escape' }, true],
    [{ key: 'a' }, true],
    [{ key: '한' }, true],
    [{ key: 'F2' }, true],
    // host shortcuts stay reachable from inside the pane
    [{ key: 's', ctrlKey: true }, false],
    [{ key: 'p', ctrlKey: true }, false],
    [{ key: 'f', ctrlKey: true }, false],
    [{ key: 'k', metaKey: true }, false],
    [{ key: 'F5' }, false],
    [{ key: 'F11' }, false],
    [{ key: 'ArrowLeft', altKey: true }, false],
  ])('%j -> %s', (event, expected) => {
    expect(paneHandlesKey(event)).toBe(expected);
  });
});

describe('editor clipboard helpers', () => {
  it('copies the VISIBLE text of the selection as TSV', () => {
    const sheet = createEmptySheet('S', 's');
    sheet.cells[cellKey(0, 0)] = { raw: '1234', value: 1234, style: { numFmt: '#,##0' } };
    sheet.cells[cellKey(0, 1)] = { raw: 'x', value: 'x' };
    sheet.cells[cellKey(1, 0)] = { raw: '=1+1', value: 2 };
    const tsv = selectionToTsv(sheet, { startRow: 0, startCol: 0, endRow: 1, endCol: 1 });
    expect(tsv.split('\n').map((line) => line.split('\t'))).toEqual([
      ['1,234', 'x'],
      ['2', ''],
    ]);
  });

  it('parses pasted text into a matrix and refuses empty or huge pastes', () => {
    expect(parsePastedMatrix('a\tb\nc\td')).toEqual([
      ['a', 'b'],
      ['c', 'd'],
    ]);
    expect(parsePastedMatrix('')).toBeNull();
    const huge = Array.from({ length: MAX_PASTE_CELLS + 1 }, () => 'x').join('\n');
    expect(parsePastedMatrix(huge)).toBeNull();
  });
});
