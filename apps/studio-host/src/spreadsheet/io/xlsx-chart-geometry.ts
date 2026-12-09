import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, type Worksheet } from '../engine/workbook-model';

/**
 * Conversion between chart boxes (grid pixels, as stored in `ChartSpec`) and spreadsheet drawing
 * anchors (cell + EMU offset). Pure; mirrors the grid geometry of `ui/sheet-grid.ts`.
 */

/** Same values as `HEADER_COL_W` / `HEADER_ROW_H` in `ui/sheet-grid.ts` (chart x/y include the headers). */
export const GRID_HEADER_W = 46;
export const GRID_HEADER_H = 24;
export const EMU_PER_PX = 9525;

/** Hard stop for the cell walk (Excel's last column/row). */
const MAX_COL = 16383;
const MAX_ROW = 1048575;

export interface AnchorPoint {
  col: number;
  colOff: number;
  row: number;
  rowOff: number;
}

export interface ChartBox {
  x: number;
  y: number;
  width: number;
  height: number;
}

type Geometry = Pick<Worksheet, 'colWidths' | 'rowHeights'>;

function colWidth(sheet: Geometry, col: number): number {
  const width = sheet.colWidths[col];
  return typeof width === 'number' && width >= 0 ? width : DEFAULT_COL_WIDTH;
}

function rowHeight(sheet: Geometry, row: number): number {
  const height = sheet.rowHeights[row];
  return typeof height === 'number' && height >= 0 ? height : DEFAULT_ROW_HEIGHT;
}

function locate(size: (index: number) => number, pos: number, max: number): { index: number; offsetPx: number } {
  let acc = 0;
  for (let index = 0; index <= max; index += 1) {
    const span = size(index);
    if (pos < acc + span) return { index, offsetPx: pos - acc };
    acc += span;
  }
  return { index: max, offsetPx: 0 };
}

function offsetOf(size: (index: number) => number, index: number): number {
  let acc = 0;
  for (let i = 0; i < index; i += 1) acc += size(i);
  return acc;
}

/** Cell-area pixel position (origin = A1 top-left, headers excluded) -> anchor point. */
export function pxToAnchorPoint(sheet: Geometry, xPx: number, yPx: number): AnchorPoint {
  const x = Number.isFinite(xPx) ? Math.max(0, xPx) : 0;
  const y = Number.isFinite(yPx) ? Math.max(0, yPx) : 0;
  const col = locate((c) => colWidth(sheet, c), x, MAX_COL);
  const row = locate((r) => rowHeight(sheet, r), y, MAX_ROW);
  return {
    col: col.index,
    colOff: Math.round(col.offsetPx * EMU_PER_PX),
    row: row.index,
    rowOff: Math.round(row.offsetPx * EMU_PER_PX),
  };
}

/** Anchor point -> cell-area pixel position. */
export function anchorPointToPx(sheet: Geometry, point: AnchorPoint): { x: number; y: number } {
  return {
    x: offsetOf((c) => colWidth(sheet, c), point.col) + point.colOff / EMU_PER_PX,
    y: offsetOf((r) => rowHeight(sheet, r), point.row) + point.rowOff / EMU_PER_PX,
  };
}

/** Chart box in grid pixels -> twoCellAnchor `from`/`to`. */
export function chartBoxToAnchors(sheet: Geometry, box: ChartBox): { from: AnchorPoint; to: AnchorPoint } {
  const left = Math.max(0, box.x - GRID_HEADER_W);
  const top = Math.max(0, box.y - GRID_HEADER_H);
  return {
    from: pxToAnchorPoint(sheet, left, top),
    to: pxToAnchorPoint(sheet, left + Math.max(1, box.width), top + Math.max(1, box.height)),
  };
}

const MIN_CHART_W = 180;
const MIN_CHART_H = 120;

/** `from`/`to` anchors -> chart box in grid pixels (clamped to a usable minimum size). */
export function anchorsToChartBox(sheet: Geometry, from: AnchorPoint, to: AnchorPoint): ChartBox {
  const start = anchorPointToPx(sheet, from);
  const end = anchorPointToPx(sheet, to);
  return {
    x: Math.round(start.x + GRID_HEADER_W),
    y: Math.round(start.y + GRID_HEADER_H),
    width: Math.max(MIN_CHART_W, Math.round(end.x - start.x)),
    height: Math.max(MIN_CHART_H, Math.round(end.y - start.y)),
  };
}

/** `oneCellAnchor` / `absoluteAnchor` variants: top-left + extent in EMU. */
export function extentToChartBox(origin: { x: number; y: number }, cx: number, cy: number): ChartBox {
  return {
    x: Math.round(origin.x + GRID_HEADER_W),
    y: Math.round(origin.y + GRID_HEADER_H),
    width: Math.max(MIN_CHART_W, Math.round(cx / EMU_PER_PX)),
    height: Math.max(MIN_CHART_H, Math.round(cy / EMU_PER_PX)),
  };
}
