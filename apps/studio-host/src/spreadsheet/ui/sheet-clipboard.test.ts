import { GRID_MAX_COLS, GRID_MAX_ROWS } from '../engine/size-caps';
import { describe, expect, it } from 'vitest';
import { setCellFromUserInput } from '../engine/cell-edit';
import { createEmptySheet, setCellStyle, type CellData } from '../engine/workbook-model';
import { buildClipPayload, planPaste, readClipFromHtml } from './sheet-clipboard';
import { planFill, planSelectAll } from './sheet-fill';

const shown = (cell: CellData | undefined) => (cell ? String(cell.value ?? cell.raw) : '');

function sample() {
  const sheet = createEmptySheet('S');
  setCellFromUserInput(sheet, 0, 0, '2');
  setCellFromUserInput(sheet, 0, 1, '=A1+1');
  setCellStyle(sheet, 0, 1, { bold: true, bg: '#ffee00' });
  setCellFromUserInput(sheet, 1, 0, '<b>&"x"');
  return sheet;
}

describe('buildClipPayload / readClipFromHtml', () => {
  it('writes TSV text, a styled HTML table and the raw formulas privately', () => {
    const payload = buildClipPayload(sample(), { startRow: 0, startCol: 0, endRow: 1, endCol: 1 }, shown);
    expect(payload.tsv).toBe('2\t=A1+1\n<b>&"x"\t');
    expect(payload.html).toContain('font-weight:bold');
    expect(payload.html).toContain('background-color:#ffee00');
    expect(payload.html).toContain('&lt;b&gt;&amp;&quot;x&quot;');
    const clip = readClipFromHtml(`<meta charset="utf-8">${payload.html}`);
    expect(clip?.cells[0][1]).toEqual({ raw: '=A1+1', style: expect.objectContaining({ bold: true }) });
    expect(clip?.origin).toEqual({ row: 0, col: 0 });
  });

  it('sanitizes a forged payload: non-string raws, unknown style keys and bad values are dropped', () => {
    const forged = { v: 1, origin: { row: 0, col: 0 }, cells: [[{ raw: 5, style: { bold: true, onclick: 'x', hAlign: 'evil', color: 3, borders: { top: { style: 'thin' }, left: { style: 'zz' } } } }], 'no-row'] };
    expect(readClipFromHtml(`<table data-hop-sheet-clip="${encodeURIComponent(JSON.stringify(forged))}">`)).toBeNull();
    forged.cells = [[{ raw: 5, style: { bold: true, onclick: 'x', hAlign: 'evil', color: 3, borders: { top: { style: 'thin' }, left: { style: 'zz' } } } }]] as never;
    const clip = readClipFromHtml(`<table data-hop-sheet-clip="${encodeURIComponent(JSON.stringify(forged))}">`);
    expect(clip?.cells[0][0]).toEqual({ raw: '', style: { bold: true, borders: { top: { style: 'thin' } } } });
  });

  it('drops non-hex colours and clamps forged font sizes', () => {
    const forged = { v: 1, origin: { row: 0, col: 0 }, cells: [
      [{ raw: 'a', style: { color: 'red;x:expression(1)', bg: '#ffee00', fontSizePt: 1e9, borders: { top: { style: 'thin', color: 'url(x)' } } } }],
      [{ raw: 'b', style: { fontSizePt: -4 } }],
    ] };
    const clip = readClipFromHtml(`<table data-hop-sheet-clip="${encodeURIComponent(JSON.stringify(forged))}">`);
    expect(clip?.cells[0][0].style).toEqual({ bg: '#ffee00', fontSizePt: 409, borders: { top: { style: 'thin' } } });
    expect(clip?.cells[1][0].style).toEqual({ fontSizePt: 1 });
  });

  it('ignores foreign or broken HTML', () => {
    expect(readClipFromHtml('<table><tr><td>1</td></tr></table>')).toBeNull();
    expect(readClipFromHtml('<table data-hop-sheet-clip="%E0%A4%A">')).toBeNull();
    expect(readClipFromHtml(null)).toBeNull();
  });
});

describe('planPaste', () => {
  const bounds = { rows: 500, cols: 52 };

  it('shifts relative references by the paste offset and keeps styles', () => {
    const { clip } = buildClipPayload(sample(), { startRow: 0, startCol: 1, endRow: 0, endCol: 1 }, shown);
    const plan = planPaste({ clip, text: '' }, { row: 4, col: 3 }, bounds);
    expect(plan.cells).toEqual([{ row: 4, col: 3, raw: '=C5+1', style: expect.objectContaining({ bold: true }) }]);
    expect(plan.clamped).toBe(false);
  });

  it('keeps references of a cut as written', () => {
    const { clip } = buildClipPayload(sample(), { startRow: 0, startCol: 1, endRow: 0, endCol: 1 }, shown, true);
    expect(planPaste({ clip, text: '' }, { row: 4, col: 3 }, bounds).cells[0].raw).toBe('=A1+1');
  });

  it('pastes plain TSV from other apps as user input', () => {
    const plan = planPaste({ clip: null, text: 'a\tb\r\nc\td\r\n' }, { row: 1, col: 1 }, bounds);
    expect(plan.cells.map((c) => [c.row, c.col, c.raw])).toEqual([[1, 1, 'a'], [1, 2, 'b'], [2, 1, 'c'], [2, 2, 'd']]);
  });

  it('drops cells beyond the grid and reports the clamp', () => {
    const plan = planPaste({ clip: null, text: '1\t2\t3\n4\t5\t6' }, { row: 499, col: 50 }, bounds);
    expect(plan.cells.map((c) => [c.row, c.col])).toEqual([[499, 50], [499, 51]]);
    expect(plan).toMatchObject({ rows: 1, cols: 2, clamped: true });
  });
});

describe('planFill / planSelectAll', () => {
  it('Ctrl+D copies the first row down with shifted formulas', () => {
    const cells = planFill(sample(), { startRow: 0, startCol: 1, endRow: 2, endCol: 1 }, 'down');
    expect(cells.map((c) => c.raw)).toEqual(['=A2+1', '=A3+1']);
    expect(cells[0].style?.bold).toBe(true);
  });

  it('a one-row selection fills from the row above; none above means nothing to do', () => {
    expect(planFill(sample(), { startRow: 1, startCol: 1, endRow: 1, endCol: 1 }, 'down').map((c) => c.raw)).toEqual(['=A2+1']);
    expect(planFill(sample(), { startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, 'down')).toEqual([]);
  });

  it('Ctrl+R copies the first column right', () => {
    expect(planFill(sample(), { startRow: 0, startCol: 0, endRow: 0, endCol: 1 }, 'right').map((c) => c.raw)).toEqual(['2']);
  });

  it('Ctrl+A selects the data region, then the whole grid', () => {
    const sheet = sample();
    const region = planSelectAll(sheet, { startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
    expect(region).toEqual({ startRow: 0, startCol: 0, endRow: 1, endCol: 1 });
    expect(planSelectAll(sheet, region)).toMatchObject({ startRow: 0, startCol: 0, endRow: GRID_MAX_ROWS - 1, endCol: GRID_MAX_COLS - 1 });
  });
});
