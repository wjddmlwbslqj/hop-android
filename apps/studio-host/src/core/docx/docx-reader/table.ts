import { NO_BORDER, type Block, type BoxBorders, type TableBlock, type TableCell, type TableRow } from '../model';
import { attr, childElements, childPath, firstChild, type XmlElement } from '../xml';
import { twipsToHwp } from '../units';
import type { BorderSet } from './borders';
import { MAX_NESTING, type BlockScope, type ReaderContext } from './context';
import { numberAttr, onOff, valAttr } from './ooxml-values';
import { readParagraph } from './paragraph';
import { resolveCellProps, resolveTableProps, type TableProps } from './table-props';
import type { TableStyleLayer } from './styles';

interface RawCell {
  col: number;
  colSpan: number;
  vMerge: 'restart' | 'continue' | null;
  tc: XmlElement | null;
  width: number | null;
}

interface RawRow {
  tr: XmlElement;
  cells: RawCell[];
}

const MIN_COLUMN_WIDTH = 284;
const FALLBACK_COLUMN_WIDTH = 4000;

export function readTable(tbl: XmlElement, ctx: ReaderContext, scope: BlockScope): Block[] {
  if (scope.depth >= MAX_NESTING) {
    ctx.warnings.add('docx:nesting-too-deep');
    return collectRows(tbl).flatMap((row) => childElements(row, 'w:tc').flatMap((tc) => ctx.readBlocks(tc, scope)));
  }
  const tblPr = firstChild(tbl, 'w:tblPr');
  const style = ctx.styles.tableStyle(valAttr(firstChild(tblPr, 'w:tblStyle')));
  const props = resolveTableProps([...style.tblPrChain, tblPr]);
  const rows = collectRows(tbl).map(readRawRow);
  const columnWidths = buildGrid(tbl, rows, ctx);
  const cellScope: BlockScope = { partPath: scope.partPath, table: style, depth: scope.depth + 1, trailing: [] };
  const builder = new CellBuilder(ctx, cellScope, style, props, rows, columnWidths.length);
  const table: TableBlock = {
    kind: 'table',
    columnWidths,
    rows: rows.map((row, index) => builder.row(row, index)),
    align: props.align,
    indentLeft: props.indentLeft,
    cellMargins: props.cellMargins,
  };
  return table.rows.length > 0 ? [table] : [];
}

/** `w:tr` elements, unwrapping content controls and custom XML around rows. */
function collectRows(tbl: XmlElement): XmlElement[] {
  const rows: XmlElement[] = [];
  for (const child of childElements(tbl)) {
    if (child.name === 'w:tr') rows.push(child);
    else if (child.name === 'w:sdt') rows.push(...collectRows(firstChild(child, 'w:sdtContent') ?? child));
    else if (child.name === 'w:customXml') rows.push(...collectRows(child));
  }
  return rows;
}

function collectCells(tr: XmlElement): XmlElement[] {
  const cells: XmlElement[] = [];
  for (const child of childElements(tr)) {
    if (child.name === 'w:tc') cells.push(child);
    else if (child.name === 'w:sdt') cells.push(...collectCells(firstChild(child, 'w:sdtContent') ?? child));
    else if (child.name === 'w:customXml') cells.push(...collectCells(child));
  }
  return cells;
}

function readRawRow(tr: XmlElement): RawRow {
  const trPr = firstChild(tr, 'w:trPr');
  let col = numberAttr(firstChild(trPr, 'w:gridBefore'), 'w:val') ?? 0;
  const cells: RawCell[] = [];
  for (const tc of collectCells(tr)) {
    const tcPr = firstChild(tc, 'w:tcPr');
    const colSpan = Math.max(1, numberAttr(firstChild(tcPr, 'w:gridSpan'), 'w:val') ?? 1);
    const vMergeElement = firstChild(tcPr, 'w:vMerge');
    const vMerge = vMergeElement ? (valAttr(vMergeElement) === 'restart' ? 'restart' : 'continue') : null;
    const tcW = firstChild(tcPr, 'w:tcW');
    const width = tcW && (attr(tcW, 'w:type') ?? 'dxa') === 'dxa' ? twipsToHwp(numberAttr(tcW, 'w:w') ?? 0) : null;
    cells.push({ col, colSpan, vMerge, tc, width });
    col += colSpan;
  }
  return { tr, cells };
}

function buildGrid(tbl: XmlElement, rows: RawRow[], ctx: ReaderContext): number[] {
  const grid = childElements(childPath(tbl, 'w:tblGrid') ?? tbl, 'w:gridCol')
    .map((col) => twipsToHwp(numberAttr(col, 'w:w') ?? 0));
  const needed = Math.max(0, ...rows.map((row) => row.cells.reduce((end, cell) => Math.max(end, cell.col + cell.colSpan), 0)));
  if (needed > grid.length) {
    if (grid.length > 0) ctx.warnings.add('docx:table-grid-repaired');
    for (let col = grid.length; col < needed; col += 1) grid.push(widthFromCells(rows, col));
  }
  return grid.map((width) => Math.max(MIN_COLUMN_WIDTH, width));
}

function widthFromCells(rows: RawRow[], col: number): number {
  for (const row of rows) {
    const cell = row.cells.find((candidate) => candidate.col <= col && col < candidate.col + candidate.colSpan);
    if (cell?.width) return Math.round(cell.width / cell.colSpan);
  }
  return FALLBACK_COLUMN_WIDTH;
}

class CellBuilder {
  constructor(
    private readonly ctx: ReaderContext,
    private readonly scope: BlockScope,
    private readonly style: TableStyleLayer,
    private readonly props: TableProps,
    private readonly rows: RawRow[],
    private readonly columnCount: number,
  ) {}

  row(raw: RawRow, rowIndex: number): TableRow {
    const trPr = firstChild(raw.tr, 'w:trPr');
    const heightElement = firstChild(trPr, 'w:trHeight');
    const rule = attr(heightElement, 'w:hRule');
    const height = numberAttr(heightElement, 'w:val');
    const cells: TableCell[] = [];
    let nextCol = 0;
    for (const cell of raw.cells) {
      if (cell.col > nextCol) cells.push(this.filler(nextCol, cell.col - nextCol));
      nextCol = cell.col + cell.colSpan;
      if (cell.vMerge === 'continue' && this.hasMergeOrigin(rowIndex, cell.col)) continue;
      cells.push(this.cell(cell, rowIndex));
    }
    if (nextCol < this.columnCount) cells.push(this.filler(nextCol, this.columnCount - nextCol));
    return {
      height: height ? twipsToHwp(height) : null,
      heightRule: rule === 'exact' ? 'exact' : height ? 'atLeast' : 'auto',
      isHeader: onOff(firstChild(trPr, 'w:tblHeader')) ?? false,
      cells,
    };
  }

  private cell(raw: RawCell, rowIndex: number): TableCell {
    const cellProps = resolveCellProps([...this.style.tcPrChain, firstChild(raw.tc, 'w:tcPr')]);
    const rowSpan = this.rowSpan(rowIndex, raw.col);
    const hasMargins = Object.keys(cellProps.margins).length > 0;
    return {
      col: raw.col,
      colSpan: raw.colSpan,
      rowSpan,
      blocks: this.blocks(raw.tc),
      borders: this.borders(cellProps.borders, rowIndex, rowSpan, raw.col, raw.colSpan),
      fill: cellProps.shading === undefined ? this.props.shading : cellProps.shading,
      verticalAlign: cellProps.verticalAlign ?? 'top',
      margins: hasMargins ? { ...this.props.cellMargins, ...cellProps.margins } : null,
    };
  }

  /** Empty, borderless cell that fills grid positions Word leaves blank (gridBefore/After, short rows). */
  private filler(col: number, colSpan: number): TableCell {
    const borders: BoxBorders = { top: NO_BORDER, bottom: NO_BORDER, left: NO_BORDER, right: NO_BORDER };
    return { col, colSpan, rowSpan: 1, blocks: this.blocks(null), borders, fill: null, verticalAlign: 'top', margins: null };
  }

  private blocks(tc: XmlElement | null): Block[] {
    const blocks = tc ? this.ctx.readBlocks(tc, this.scope) : [];
    if (blocks.length > 0) return blocks;
    return readParagraph({ name: 'w:p', attrs: {}, children: [] }, this.ctx, this.scope).blocks;
  }

  private hasMergeOrigin(rowIndex: number, col: number): boolean {
    return rowIndex > 0 && this.rows[rowIndex - 1].cells.some((cell) => cell.col === col && cell.vMerge !== null);
  }

  private rowSpan(rowIndex: number, col: number): number {
    let span = 1;
    for (let next = rowIndex + 1; next < this.rows.length; next += 1) {
      const below = this.rows[next].cells.find((cell) => cell.col === col);
      if (below?.vMerge !== 'continue') break;
      span += 1;
    }
    const own = this.rows[rowIndex].cells.find((cell) => cell.col === col);
    return own?.vMerge === null ? 1 : span;
  }

  private borders(cell: BorderSet, row: number, rowSpan: number, col: number, colSpan: number): BoxBorders {
    const table = this.props.borders;
    const lastRow = row + rowSpan >= this.rows.length;
    const lastCol = col + colSpan >= this.columnCount;
    return {
      top: cell.top ?? (row === 0 ? table.top : table.insideH) ?? NO_BORDER,
      bottom: cell.bottom ?? (lastRow ? table.bottom : table.insideH) ?? NO_BORDER,
      left: cell.left ?? (col === 0 ? table.left : table.insideV) ?? NO_BORDER,
      right: cell.right ?? (lastCol ? table.right : table.insideV) ?? NO_BORDER,
    };
  }
}
