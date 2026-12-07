import type { Alignment, BoxMargins, TableBlock, TableCell, TableRow } from '../model';
import { attr, childElements, firstChild, type XmlElement } from '../xml';
import type { HwpxReaderContext } from './context';
import { columnWidths, type CellGeometry } from './table-grid';
import { flagAttr, intAttr, signedAttr } from './values';

const VERTICAL_ALIGN: Record<string, TableCell['verticalAlign']> = { TOP: 'top', CENTER: 'center', BOTTOM: 'bottom' };

interface RawCell extends CellGeometry {
  tc: XmlElement;
  height: number;
}

/** `hp:tbl` -> model table. Cells covered by a merge are omitted, as the model requires. */
export function readTable(tbl: XmlElement, ctx: HwpxReaderContext, depth: number, paragraphAlign: Alignment): TableBlock | null {
  const cells = childElements(tbl, 'hp:tr').flatMap((tr, rowIndex) => childElements(tr, 'hp:tc').map((tc) => rawCell(tc, rowIndex)));
  if (cells.length === 0) return null;
  const rowCount = Math.max(intAttr(tbl, 'rowCnt'), ...cells.map((cell) => cell.row + cell.rowSpan));
  const colCount = Math.max(intAttr(tbl, 'colCnt'), ...cells.map((cell) => cell.col + cell.colSpan));
  const inMargin = firstChild(tbl, 'hp:inMargin');
  const repeatHeader = flagAttr(tbl, 'repeatHeader');
  const rows: TableRow[] = [];
  let headerRun = repeatHeader;
  for (let row = 0; row < rowCount; row += 1) {
    const rowCells = cells.filter((cell) => cell.row === row).sort((a, b) => a.col - b.col);
    headerRun = headerRun && rowCells.length > 0 && rowCells.every((cell) => flagAttr(cell.tc, 'header'));
    rows.push({
      height: rowHeight(rowCells),
      heightRule: 'atLeast',
      isHeader: headerRun,
      cells: rowCells.map((cell) => readCell(cell, ctx, depth)),
    });
  }
  return {
    kind: 'table',
    columnWidths: columnWidths(cells, colCount),
    rows,
    ...tableAlignment(firstChild(tbl, 'hp:pos'), paragraphAlign),
    cellMargins: margins(inMargin),
  };
}

function rawCell(tc: XmlElement, rowIndex: number): RawCell {
  const address = firstChild(tc, 'hp:cellAddr');
  const span = firstChild(tc, 'hp:cellSpan');
  const size = firstChild(tc, 'hp:cellSz');
  return {
    tc,
    row: address ? intAttr(address, 'rowAddr', rowIndex) : rowIndex,
    col: Math.max(0, intAttr(address, 'colAddr', 0)),
    rowSpan: Math.max(1, intAttr(span, 'rowSpan', 1)),
    colSpan: Math.max(1, intAttr(span, 'colSpan', 1)),
    width: Math.max(0, intAttr(size, 'width', 0)),
    height: Math.max(0, intAttr(size, 'height', 0)),
  };
}

/** HWP rows grow with their content, so the stored height is a minimum. */
function rowHeight(cells: RawCell[]): number | null {
  const heights = cells.filter((cell) => cell.rowSpan === 1 && cell.height > 0).map((cell) => cell.height);
  return heights.length > 0 ? Math.min(...heights) : null;
}

function readCell(cell: RawCell, ctx: HwpxReaderContext, depth: number): TableCell {
  const subList = firstChild(cell.tc, 'hp:subList');
  const borderFill = ctx.header.borderFills.get(attr(cell.tc, 'borderFillIDRef'));
  const blocks = subList ? ctx.readParagraphs(subList, { depth, body: false }) : [];
  return {
    col: cell.col,
    colSpan: cell.colSpan,
    rowSpan: cell.rowSpan,
    blocks,
    borders: { ...borderFill.borders },
    fill: borderFill.fill,
    verticalAlign: VERTICAL_ALIGN[attr(subList, 'vertAlign') ?? ''] ?? 'top',
    margins: flagAttr(cell.tc, 'hasMargin') ? margins(firstChild(cell.tc, 'hp:cellMargin')) : null,
  };
}

function margins(element: XmlElement | null): BoxMargins {
  return {
    top: intAttr(element, 'top'),
    bottom: intAttr(element, 'bottom'),
    left: intAttr(element, 'left'),
    right: intAttr(element, 'right'),
  };
}

/** A table placed like a character follows its paragraph's alignment; a floating one its own position. */
function tableAlignment(pos: XmlElement | null, paragraphAlign: Alignment): Pick<TableBlock, 'align' | 'indentLeft'> {
  if (flagAttr(pos, 'treatAsChar')) {
    return { align: paragraphAlign === 'center' || paragraphAlign === 'right' ? paragraphAlign : 'left', indentLeft: 0 };
  }
  const horzAlign = attr(pos, 'horzAlign') ?? 'LEFT';
  if (horzAlign === 'CENTER') return { align: 'center', indentLeft: 0 };
  if (horzAlign === 'RIGHT' || horzAlign === 'OUTSIDE') return { align: 'right', indentLeft: 0 };
  const relativeToText = ['COLUMN', 'PARA'].includes(attr(pos, 'horzRelTo') ?? 'COLUMN');
  return { align: 'left', indentLeft: relativeToText ? Math.max(0, signedAttr(pos, 'horzOffset')) : 0 };
}
