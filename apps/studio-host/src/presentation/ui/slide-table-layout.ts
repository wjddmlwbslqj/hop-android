/**
 * PURE geometry of a slide table, mirroring the DOM `<table class="hop-sl-table">`: fixed layout filling the element
 * box (extra width/height distributed proportionally), 12px text, cell padding 4px 6px, wrapped + vertically centered
 * cell text, 1px collapsed borders.
 */
import type { TableElement } from '../model/slide-model';
import {
  layoutParagraphs,
  type MeasureFn,
  type MetricsFn,
  type TextLayoutResult,
} from './slide-text-layout';

export const TABLE_FONT_SIZE = 12;
// padding 4px 6px + half of the 1px collapsed border on every side
export const TABLE_PAD_X = 6.5;
export const TABLE_PAD_Y = 4.5;
const MIN_COL_WIDTH = 20;

export interface TableCellGeometry {
  row: number;
  col: number;
  x: number;
  y: number;
  w: number;
  h: number;
  fill?: string;
  layout: TextLayoutResult;
}

export interface TableGeometry {
  cells: TableCellGeometry[];
  colWidths: number[];
  rowHeights: number[];
  width: number;
  height: number;
}

export interface TableLayoutEnv {
  measure: MeasureFn;
  metrics: MetricsFn;
  baseFontFamily: string;
  bodyColor: string;
}

function resolveColumnWidths(el: TableElement, cols: number): number[] {
  const specified = Array.from({ length: cols }, (_v, i) => (el.colWidths[i] && el.colWidths[i] > 0 ? el.colWidths[i] : 0));
  const fixed = specified.reduce((a, b) => a + b, 0);
  const free = specified.filter((w) => w === 0).length;
  const share = free ? Math.max(MIN_COL_WIDTH, (el.w - fixed) / free) : 0;
  const widths = specified.map((w) => (w > 0 ? w : share));
  const total = widths.reduce((a, b) => a + b, 0);
  return total > 0 && total < el.w ? widths.map((w) => (w * el.w) / total) : widths;
}

function cellLayout(el: TableElement, env: TableLayoutEnv, row: number, col: number, width: number, height: number): TextLayoutResult {
  const cell = el.rows[row]?.cells[col];
  const font = `${cell?.bold ? '700 ' : ''}${TABLE_FONT_SIZE}px ${env.baseFontFamily}`;
  const m = env.metrics(font, TABLE_FONT_SIZE);
  // CSS `line-height: normal` = font ascent + descent (+ line gap, not available) for the primary font.
  const normal = (m.ascent + m.descent) / TABLE_FONT_SIZE;
  return layoutParagraphs(
    [{ align: cell?.align ?? 'center', lineHeight: normal, runs: [{ text: cell?.text ?? '', bold: Boolean(cell?.bold), fontSize: TABLE_FONT_SIZE, color: cell?.color ?? env.bodyColor }] }],
    {
      width,
      height,
      verticalAlign: 'middle',
      defaultColor: env.bodyColor,
      baseFontSize: TABLE_FONT_SIZE,
      baseFontFamily: env.baseFontFamily,
      paddingX: TABLE_PAD_X,
      paddingY: TABLE_PAD_Y,
      paragraphGap: 0,
    },
    env.measure,
    env.metrics,
  );
}

export function layoutTable(el: TableElement, env: TableLayoutEnv): TableGeometry {
  const cols = Math.max(1, el.colWidths.length, ...el.rows.map((r) => r.cells.length));
  const colWidths = resolveColumnWidths(el, cols);

  // Row heights: explicit height or the wrapped text height, whichever is larger.
  const rowHeights = el.rows.map((row, r) => {
    let content = 0;
    for (let c = 0; c < cols; c += 1) {
      const probe = cellLayout(el, env, r, c, colWidths[c], 1000);
      content = Math.max(content, probe.contentHeight + TABLE_PAD_Y * 2);
    }
    return Math.max(row.height ?? 0, content);
  });
  const sumH = rowHeights.reduce((a, b) => a + b, 0);
  const fitted = sumH > 0 && sumH < el.h ? rowHeights.map((h) => (h * el.h) / sumH) : rowHeights;

  const cells: TableCellGeometry[] = [];
  let y = 0;
  fitted.forEach((h, r) => {
    let x = 0;
    for (let c = 0; c < cols; c += 1) {
      const w = colWidths[c];
      cells.push({ row: r, col: c, x, y, w, h, fill: el.rows[r]?.cells[c]?.fill, layout: cellLayout(el, env, r, c, w, h) });
      x += w;
    }
    y += h;
  });
  return { cells, colWidths, rowHeights: fitted, width: colWidths.reduce((a, b) => a + b, 0), height: y };
}
