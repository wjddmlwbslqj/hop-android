import {
  DEFAULT_CHAR_FORMAT, DEFAULT_PARA_FORMAT, NO_BORDER, type BoxMargins, type TableBlock, type TableCell,
} from '../model';
import { el, type XmlElement } from '../xml';
import type { WriterContext } from './context';
import { paragraphElement, subListElement } from './elements';

const VERTICAL_ALIGN = { top: 'TOP', center: 'CENTER', bottom: 'BOTTOM' } as const;

function sum(values: number[], from: number, count: number): number {
  let total = 0;
  for (let index = from; index < from + count && index < values.length; index += 1) total += values[index];
  return total;
}

/**
 * A DOCX table becomes its own paragraph holding one `hp:tbl` that flows with
 * the text (not treated as a character) so it can split across pages.
 */
export function writeTableParagraph(table: TableBlock, ctx: WriterContext): XmlElement {
  const paraPrId = ctx.refs.paraPr({ ...DEFAULT_PARA_FORMAT }, { type: 'NONE', idRef: 0, level: 0 });
  const charPrId = ctx.refs.charPr({ ...DEFAULT_CHAR_FORMAT });
  return paragraphElement(ctx, paraPrId, false, [el('hp:run', { charPrIDRef: charPrId }, [tableElement(table, ctx)])]);
}

function rowHeights(table: TableBlock): number[] {
  const minimum = table.cellMargins.top + table.cellMargins.bottom;
  return table.rows.map((row) => Math.max(row.height ?? 0, minimum));
}

function tableElement(table: TableBlock, ctx: WriterContext): XmlElement {
  const heights = rowHeights(table);
  const width = sum(table.columnWidths, 0, table.columnWidths.length);
  const height = sum(heights, 0, heights.length);
  const noBorders = { top: NO_BORDER, bottom: NO_BORDER, left: NO_BORDER, right: NO_BORDER };
  const { cellMargins: margins } = table;
  const rows = table.rows.map((row, rowIndex) => el('hp:tr', {}, row.cells.map(
    (cell) => cellElement(cell, rowIndex, row.isHeader, table, heights, ctx),
  )));
  return el('hp:tbl', {
    id: ctx.nextInstanceId(),
    zOrder: 0,
    numberingType: 'TABLE',
    textWrap: 'TOP_AND_BOTTOM',
    textFlow: 'BOTH_SIDES',
    lock: 0,
    dropcapstyle: 'None',
    pageBreak: 'CELL',
    repeatHeader: table.rows[0]?.isHeader ? 1 : 0,
    rowCnt: table.rows.length,
    colCnt: table.columnWidths.length,
    cellSpacing: 0,
    borderFillIDRef: ctx.refs.borderFill({ borders: noBorders, fill: null }),
    noAdjust: 0,
  }, [
    el('hp:sz', { width, widthRelTo: 'ABSOLUTE', height, heightRelTo: 'ABSOLUTE', protect: 0 }),
    el('hp:pos', {
      treatAsChar: 0, affectLSpacing: 0, flowWithText: 1, allowOverlap: 0, holdAnchorAndSO: 0,
      vertRelTo: 'PARA', horzRelTo: 'COLUMN', vertAlign: 'TOP', horzAlign: table.align.toUpperCase(),
      vertOffset: 0, horzOffset: table.align === 'left' ? table.indentLeft : 0,
    }),
    el('hp:outMargin', { left: 0, right: 0, top: 0, bottom: 0 }),
    el('hp:inMargin', { left: margins.left, right: margins.right, top: margins.top, bottom: margins.bottom }),
    ...rows,
  ]);
}

/**
 * HWP drops the space before the first and after the last paragraph of a
 * cell while Word keeps both, so that spacing moves into the cell margins.
 */
function effectiveCellMargins(cell: TableCell, table: TableBlock): { margins: BoxMargins; custom: boolean } {
  const base = cell.margins ?? table.cellMargins;
  const first = cell.blocks[0];
  const last = cell.blocks[cell.blocks.length - 1];
  const extraTop = first?.kind === 'paragraph' ? first.para.spaceBefore : 0;
  const extraBottom = last?.kind === 'paragraph' ? last.para.spaceAfter : 0;
  const margins = { ...base, top: base.top + extraTop, bottom: base.bottom + extraBottom };
  return { margins, custom: cell.margins !== null || extraTop > 0 || extraBottom > 0 };
}

function cellElement(
  cell: TableCell, rowIndex: number, isHeader: boolean, table: TableBlock, heights: number[], ctx: WriterContext,
): XmlElement {
  const { margins, custom } = effectiveCellMargins(cell, table);
  const width = sum(table.columnWidths, cell.col, cell.colSpan);
  const height = sum(heights, rowIndex, cell.rowSpan);
  const paragraphs = ctx.writeBlocks(cell.blocks, { allowPageBreaks: false });
  return el('hp:tc', {
    name: '',
    header: isHeader ? 1 : 0,
    hasMargin: custom ? 1 : 0,
    protect: 0,
    editable: 0,
    dirty: 0,
    borderFillIDRef: ctx.refs.borderFill({ borders: cell.borders, fill: cell.fill }),
  }, [
    subListElement(paragraphs, { vertAlign: VERTICAL_ALIGN[cell.verticalAlign] }),
    el('hp:cellAddr', { colAddr: cell.col, rowAddr: rowIndex }),
    el('hp:cellSpan', { colSpan: cell.colSpan, rowSpan: cell.rowSpan }),
    el('hp:cellSz', { width, height }),
    el('hp:cellMargin', { left: margins.left, right: margins.right, top: margins.top, bottom: margins.bottom }),
  ]);
}
