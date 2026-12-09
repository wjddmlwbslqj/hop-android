import { describe, expect, it } from 'vitest';
import { createTableElement } from '../model/slide-model';
import { getSlideTheme } from '../model/themes';
import { layoutTable, type TableLayoutEnv } from './slide-table-layout';

const env: TableLayoutEnv = {
  measure: (text) => Array.from(text).length * 6,
  metrics: () => ({ ascent: 10, descent: 3 }),
  baseFontFamily: 'sans-serif',
  bodyColor: '#222222',
};
const theme = getSlideTheme('clean');

describe('layoutTable', () => {
  it('lays out a grid that fills the element box', () => {
    const el = createTableElement([['a', 'b', 'c'], ['1', '2', '3']], theme, { w: 300, h: 200 });
    const geo = layoutTable(el, env);
    expect(geo.colWidths).toHaveLength(3);
    expect(geo.width).toBeCloseTo(300);
    expect(geo.height).toBeCloseTo(200); // 2 x 44 rows stretched to the element height
    expect(geo.cells).toHaveLength(6);
    expect(geo.cells[4]).toMatchObject({ row: 1, col: 1 });
  });

  it('keeps explicit column widths when they overflow the element', () => {
    const el = createTableElement([['a', 'b']], theme, { w: 100, colWidths: [80, 80] });
    expect(layoutTable(el, env).width).toBe(160);
  });

  it('distributes free columns over the remaining width', () => {
    const el = createTableElement([['a', 'b', 'c']], theme, { w: 300, colWidths: [100, 0, 0] });
    const geo = layoutTable(el, env);
    expect(geo.colWidths).toEqual([100, 100, 100]);
  });

  it('grows a row when wrapped cell text needs more height than the row height', () => {
    const el = createTableElement([['h1', 'h2'], ['긴 문장입니다 긴 문장입니다 긴 문장입니다 긴 문장입니다', 'x']], theme, { w: 120, h: 10 });
    const geo = layoutTable(el, env);
    expect(geo.rowHeights[0]).toBe(44);
    expect(geo.rowHeights[1]).toBeGreaterThan(44);
    const wrapped = geo.cells.find((c) => c.row === 1 && c.col === 0);
    expect(wrapped?.layout.lines.length).toBeGreaterThan(1);
  });

  it('centers by default and honors per-cell alignment, bold and color', () => {
    const el = createTableElement([['abc']], theme, { w: 200 });
    el.rows[0].cells[0].align = 'right';
    el.rows[0].cells[0].bold = true;
    el.rows[0].cells[0].color = '#ff0000';
    const run = layoutTable(el, env).cells[0].layout.lines[0].runs[0];
    expect(run.color).toBe('#ff0000');
    expect(run.font.startsWith('700 12px')).toBe(true);
    expect(run.x + run.width).toBeCloseTo(200 - 6.5);
  });

  it('tolerates ragged rows, missing widths and empty tables', () => {
    const el = createTableElement([['a', 'b', 'c'], ['1']], theme, { w: 300 });
    el.colWidths = [];
    const geo = layoutTable(el, env);
    expect(geo.cells).toHaveLength(6);
    expect(Number.isFinite(geo.width)).toBe(true);
    const empty = layoutTable({ ...el, rows: [], colWidths: [] }, env);
    expect(empty.cells).toHaveLength(0);
    expect(empty.height).toBe(0);
  });
});
