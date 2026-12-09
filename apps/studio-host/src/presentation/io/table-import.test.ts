import { describe, expect, it } from 'vitest';
import type { TableSnapshot, TransferCell } from '../../spreadsheet/transfer/types';
import { THEME, tableEl } from '../test-support/deck-fixtures';
import { getSlideTheme } from '../model/themes';
import type { TableElement } from '../model/slide-model';
import { contrastRatio, ensureReadable, layoutTable, looksNumeric, normalizeHex, readableOn } from './table-import-layout';
import {
  MAX_IMPORT_CELL_CHARS, MAX_IMPORT_COLS, MAX_IMPORT_ROWS, snapshotFromTableElement, tableElementFromSnapshot, tableFromSnapshotDetailed,
  updateTableElementFromSnapshot,
} from './table-import';

const cell = (text: string, extra: Partial<TransferCell> = {}): TransferCell => ({ text, ...extra });
const snap = (rows: string[][], extra: Partial<TableSnapshot> = {}): TableSnapshot => ({
  rows: rows.length, cols: Math.max(0, ...rows.map((r) => r.length)), cells: rows.map((r) => r.map((t) => cell(t))), ...extra,
});
const sum = (n: number[]): number => n.reduce((a, b) => a + b, 0);

describe('colour helpers', () => {
  it('normalises hex and rgb colours, rejects the rest', () => {
    expect(normalizeHex('#abc')).toBe('#AABBCC');
    expect(normalizeHex(' #d24726 ')).toBe('#D24726');
    expect(normalizeHex('#11223344')).toBe('#112233');
    expect(normalizeHex('rgb(255, 0, 10)')).toBe('#FF000A');
    expect(normalizeHex('rgb(999,0,0)')).toBe('#FF0000');
    for (const bad of [undefined, '', 'none', 'red', '#12', 'url(#x)', 'rgb(1,2)']) expect(normalizeHex(bad)).toBeUndefined();
  });

  it('picks readable text colours', () => {
    expect(readableOn('#000000')).toBe('#FFFFFF');
    expect(readableOn('#FFFFFF')).toBe('#000000');
    expect(contrastRatio('#000000', '#FFFFFF')).toBeCloseTo(21, 0);
    expect(ensureReadable('#222222', '#FFFFFF')).toBe('#222222');
    expect(ensureReadable('#EEEEEE', '#FFFFFF')).toBe('#000000');
  });

  it('recognises numeric-looking visible text', () => {
    for (const t of ['120', '1,260,000', '₩1,260,000', '-3.5', '45%', '(120)', '12.5억원', '3 000']) expect(looksNumeric(t)).toBe(true);
    for (const t of ['', 'abc', '1분기', '2026-01-02 월', '#DIV/0!', 'N/A']) expect(looksNumeric(t)).toBe(false);
  });
});

describe('layoutTable', () => {
  const box = { x: 72, y: 120, w: 816, h: 372 };
  const base = { rows: 3, box, width: 'natural' as const, align: 'center' as const };

  it('scales natural widths into the box and centres a narrow table (min 55 % of the box)', () => {
    const wide = layoutTable({ ...base, cols: 3, naturalColW: [400, 400, 400] });
    expect(wide.w).toBe(816);
    expect(wide.x).toBe(72);
    expect(sum(wide.colWidths)).toBe(wide.w);
    const narrow = layoutTable({ ...base, cols: 2, naturalColW: [60, 60] });
    expect(narrow.w).toBe(Math.round(816 * 0.55));
    expect(narrow.x).toBe(Math.round(72 + (816 - narrow.w) / 2));
    const left = layoutTable({ ...base, cols: 2, naturalColW: [60, 60], align: 'left' });
    expect(left.x).toBe(72);
  });

  it('keeps proportions, enforces a minimum column width and survives bad numbers', () => {
    const l = layoutTable({ ...base, cols: 3, naturalColW: [300, 100, Number.NaN] });
    expect(l.colWidths[0]).toBeGreaterThan(l.colWidths[1]);
    expect(Math.min(...l.colWidths)).toBeGreaterThanOrEqual(36);
    const tiny = layoutTable({ ...base, cols: 15, box: { ...box, w: 200 }, naturalColW: Array.from({ length: 15 }, () => 1) });
    expect(Math.min(...tiny.colWidths)).toBeGreaterThanOrEqual(36);
    expect(Number.isFinite(layoutTable({ ...base, cols: 2, box: { x: 0, y: 0, w: Number.NaN, h: Number.NaN } }).w)).toBe(true);
  });

  it("'fill' uses the whole box width; heights follow the sheet and shrink to fit the box", () => {
    const fill = layoutTable({ ...base, cols: 2, width: 'fill', naturalColW: [10, 30] });
    expect(fill.w).toBe(816);
    expect(fill.colWidths[1]).toBeGreaterThan(fill.colWidths[0] * 2);
    const squeezed = layoutTable({ ...base, rows: 12, cols: 2, naturalRowH: Array.from({ length: 12 }, () => 40) });
    expect(squeezed.h).toBeLessThanOrEqual(372);
    expect(Math.min(...squeezed.rowHeights)).toBeGreaterThanOrEqual(22);
    const floor = layoutTable({ ...base, rows: 40, cols: 2, naturalRowH: Array.from({ length: 40 }, () => 30) });
    expect(Math.min(...floor.rowHeights)).toBe(22);
    expect(layoutTable({ ...base, cols: 1, naturalRowH: [10, 500, 36] }).rowHeights).toEqual([28, 72, 36]);
  });
});

describe('tableElementFromSnapshot', () => {
  const sheet: TableSnapshot = {
    rows: 3, cols: 3,
    cells: [
      [cell('분기'), cell('매출'), cell('비고')],
      [cell('1분기'), cell('₩1,260,000', { bold: true }), cell('완료', { bg: '#ffcc00', align: 'center' })],
      [cell('2분기'), cell('155', { color: '#ff0000' }), cell('진행', { bg: '#102030' })],
    ],
    colWidthsPx: [90, 140, 110], rowHeightsPx: [24, 24, 24],
  };

  it('keeps the visible text, honours bg / colour / bold / align and themes the rest', () => {
    const el = tableElementFromSnapshot(sheet, { theme: THEME, id: 't1' });
    expect(el).toMatchObject({ kind: 'table', id: 't1', name: '표', headerRow: true, stripedRows: true, rotation: 0, opacity: 1 });
    const texts = el.rows.map((r) => r.cells.map((c) => c.text));
    expect(texts).toEqual([['분기', '매출', '비고'], ['1분기', '₩1,260,000', '완료'], ['2분기', '155', '진행']]);
    const header = el.rows[0].cells;
    expect(header.every((c) => c.fill === THEME.tableHeaderBg && c.color === THEME.tableHeaderText && c.bold && c.align === 'center')).toBe(true);
    expect(el.rows[1].cells[0]).toMatchObject({ fill: THEME.surface, align: 'left', color: THEME.bodyColor });
    expect(el.rows[1].cells[1]).toMatchObject({ bold: true, align: 'right' });
    expect(el.rows[1].cells[2]).toMatchObject({ fill: '#FFCC00', color: '#000000', align: 'center' });
    expect(el.rows[2].cells[1]).toMatchObject({ color: '#FF0000' });
    expect(el.rows[2].cells[2]).toMatchObject({ fill: '#102030', color: '#FFFFFF' });
  });

  it('alternates stripes like the table factory (first body row plain)', () => {
    const el = tableElementFromSnapshot(snap([['h'], ['a'], ['b'], ['c']]), { theme: THEME });
    expect(el.rows.map((r) => r.cells[0].fill)).toEqual([THEME.tableHeaderBg, THEME.surface, THEME.tableStripeBg, THEME.surface]);
    const ref = tableEl('ref', [['h'], ['a'], ['b'], ['c']]) as TableElement;
    expect(el.rows.map((r) => r.cells[0].fill)).toEqual(ref.rows.map((r) => r.cells[0].fill));
    expect(tableElementFromSnapshot(snap([['h'], ['a'], ['b']]), { theme: THEME, stripedRows: false }).rows.map((r) => r.cells[0].fill)).toEqual([THEME.tableHeaderBg, THEME.surface, THEME.surface]);
  });

  it('uses the theme of the slide and the slide geometry', () => {
    const dark = getSlideTheme('midnight');
    const el = tableElementFromSnapshot(snap([['a', 'b'], ['1', '2']]), { theme: dark, slide: { widthPt: 720, heightPt: 540 } });
    expect(el.rows[0].cells[0].fill).toBe(dark.tableHeaderBg);
    expect(el.x).toBeGreaterThanOrEqual(54);
    expect(el.x + el.w).toBeLessThanOrEqual(720 - 54 + 1);
    expect(el.y).toBe(120);
  });

  it('scales into the requested box with consistent sizes', () => {
    const el = tableElementFromSnapshot(sheet, { box: { x: 40, y: 60, w: 500, h: 200 } });
    expect(el.x).toBeGreaterThanOrEqual(40);
    expect(el.y).toBe(60);
    expect(el.w).toBeLessThanOrEqual(500);
    expect(el.w).toBe(sum(el.colWidths));
    expect(el.h).toBe(sum(el.rows.map((r) => r.height ?? 0)));
    expect(el.colWidths[1]).toBeGreaterThan(el.colWidths[0]);
  });

  it('flattens merges: covered cells empty and equally filled', () => {
    const s = snap([['제목', '', ''], ['a', 'b', 'c']], { merges: [{ startRow: 0, startCol: 0, endRow: 0, endCol: 2 }] });
    s.cells[0][0] = cell('제목', { bg: '#ABCDEF' });
    s.cells[0][1] = cell('숨김', { bg: '#000000' });
    const el = tableElementFromSnapshot(s, { theme: THEME });
    expect(el.rows[0].cells.map((c) => [c.text, c.fill])).toEqual([['제목', '#ABCDEF'], ['', '#ABCDEF'], ['', '#ABCDEF']]);
    expect(el.rows[1].cells.map((c) => c.text)).toEqual(['a', 'b', 'c']);
  });

  it('ignores malformed merges', () => {
    const s = snap([['a', 'b']], { merges: [{ startRow: -1, startCol: 0, endRow: 0, endCol: 1 }, { startRow: 0, startCol: 5, endRow: 9, endCol: 9 }, { startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, null as never, { startRow: Number.NaN, startCol: 0, endRow: 0, endCol: 1 }] });
    expect(tableElementFromSnapshot(s).rows[0].cells.map((c) => c.text)).toEqual(['a', 'b']);
  });

  it('caps rows, columns and cell length and reports what was dropped', () => {
    const big = snap(Array.from({ length: 50 }, (_v, r) => Array.from({ length: 20 }, (_w, c) => `${r}:${c}`)));
    big.cells[3][3] = cell('가'.repeat(5000));
    const res = tableFromSnapshotDetailed(big, { theme: THEME });
    expect(res.element.rows).toHaveLength(MAX_IMPORT_ROWS);
    expect(res.element.rows[0].cells).toHaveLength(MAX_IMPORT_COLS);
    expect(res.element.colWidths).toHaveLength(MAX_IMPORT_COLS);
    expect(res.truncated).toEqual({ rows: 20, cols: 5, cells: 1 });
    const long = res.element.rows[3].cells[3].text;
    expect(Array.from(long)).toHaveLength(MAX_IMPORT_CELL_CHARS);
    expect(long.endsWith('…')).toBe(true);
    expect(res.fits).toBe(false);
    expect(tableFromSnapshotDetailed(snap([['a']])).truncated).toEqual({ rows: 0, cols: 0, cells: 0 });
    expect(tableFromSnapshotDetailed(snap([['a'], ['b']])).fits).toBe(true);
  });

  it('turns line breaks into spaces, strips control characters and keeps Korean text intact', () => {
    const el = tableElementFromSnapshot(snap([['홍길동\n(팀장)\r\n영업', 'a\u0000b\u0007c', '<b>&</b>']]));
    expect(el.rows[0].cells.map((c) => c.text)).toEqual(['홍길동 (팀장) 영업', 'abc', '<b>&</b>']);
  });

  it('handles empty, ragged and hostile snapshots without throwing', () => {
    for (const s of [
      { rows: 0, cols: 0, cells: [] },
      { rows: 5, cols: 5, cells: [] },
      { rows: 2, cols: 2, cells: [[cell('a')], []] },
      { rows: Number.NaN, cols: -3, cells: [[cell('x')]] },
      { rows: 1, cols: 1, cells: [[{ text: undefined as never, bg: 'red', color: 'url(#x)' }]] },
      { rows: 1, cols: 1, cells: null as never },
    ] as TableSnapshot[]) {
      const el = tableElementFromSnapshot(s);
      expect(el.rows.length).toBeGreaterThanOrEqual(1);
      expect(el.rows.every((r) => r.cells.length === el.colWidths.length)).toBe(true);
      expect(Number.isFinite(el.w) && Number.isFinite(el.h) && el.w > 0 && el.h > 0).toBe(true);
    }
    const ragged = tableElementFromSnapshot({ rows: 2, cols: 2, cells: [[cell('a')], []] });
    expect(ragged.rows.map((r) => r.cells.map((c) => c.text))).toEqual([['a', ''], ['', '']]);
    expect(tableElementFromSnapshot(snap([['solo']])).headerRow).toBe(false);
  });

  it('names the table with the caller label, else the factory default', () => {
    expect(tableElementFromSnapshot(snap([['a']]), { name: 'Table' }).name).toBe('Table');
    expect(tableElementFromSnapshot(snap([['a']]), { name: 'Q1 매출' }).name).toBe('Q1 매출');
  });
});

describe('snapshotFromTableElement / updateTableElementFromSnapshot', () => {
  it('turns a slide table into plain values with styles and sizes', () => {
    const el = tableEl('t', [['분기', '매출'], ['1분기', '120']]) as TableElement;
    const s = snapshotFromTableElement(el);
    expect(s).toMatchObject({ rows: 2, cols: 2 });
    expect(s.cells.map((r) => r.map((c) => c.text))).toEqual([['분기', '매출'], ['1분기', '120']]);
    expect(s.cells[0][0]).toMatchObject({ bg: THEME.tableHeaderBg, color: THEME.tableHeaderText, bold: true, align: 'center' });
    expect(s.colWidthsPx).toHaveLength(2);
    expect(s.rowHeightsPx).toEqual([44, 44]);
  });

  it('round-trips through the side sheet: texts, fills and colours survive; ragged rows are padded', () => {
    const el = tableEl('t', [['a', 'b', 'c'], ['1', '2', '3']]) as TableElement;
    el.rows[1].cells.pop();
    const back = tableElementFromSnapshot(snapshotFromTableElement(el), { theme: THEME });
    expect(back.rows.map((r) => r.cells.map((c) => c.text))).toEqual([['a', 'b', 'c'], ['1', '2', '']]);
    expect(back.rows[0].cells[0].fill).toBe(THEME.tableHeaderBg);
    expect(back.rows[0].cells[0].color).toBe(THEME.tableHeaderText);
  });

  it('is robust for odd tables', () => {
    const el = { ...(tableEl('t', [['x']]) as TableElement), rows: [], colWidths: [] };
    expect(snapshotFromTableElement(el)).toMatchObject({ rows: 0, cols: 0, cells: [] });
  });

  it('keeps identity, position and width when updating, re-splits columns and follows new content', () => {
    const el = { ...(tableEl('keep', [['a', 'b'], ['1', '2']]) as TableElement), x: 33, y: 77, rotation: 5, opacity: 0.7, zIndex: 9, animation: 'fadeIn' as const, locked: true, name: '내 표', borderColor: '#123456', w: 400, h: 100 };
    const edited = snapshotFromTableElement(el);
    edited.cells.push([cell('x'), cell('y')]);
    edited.rows = 3;
    edited.cells[1][1] = cell('999');
    const { element, truncated } = updateTableElementFromSnapshot(el, edited, { theme: THEME });
    expect(element).toMatchObject({ id: 'keep', x: 33, y: 77, rotation: 5, opacity: 0.7, zIndex: 9, animation: 'fadeIn', locked: true, name: '내 표', borderColor: '#123456' });
    expect(element.rows.map((r) => r.cells.map((c) => c.text))).toEqual([['a', 'b'], ['1', '999'], ['x', 'y']]);
    expect(element.w).toBe(400);
    expect(sum(element.colWidths)).toBe(400);
    expect(element.h).toBe(sum(element.rows.map((r) => r.height ?? 0)));
    expect(truncated).toEqual({ rows: 0, cols: 0, cells: 0 });
    expect(el.rows).toHaveLength(2);
  });

  it('adding a column keeps the old width and makes room for it', () => {
    const el = tableEl('t', [['a', 'b'], ['1', '2']]) as TableElement;
    const wider = snapshotFromTableElement(el);
    wider.cols = 3;
    wider.cells = wider.cells.map((r, i) => [...r, cell(i === 0 ? 'c' : '3')]);
    wider.colWidthsPx = undefined;
    const { element } = updateTableElementFromSnapshot(el, wider);
    expect(element.colWidths).toHaveLength(3);
    expect(element.w).toBe(el.w);
    expect(element.headerRow).toBe(true);
  });
});
