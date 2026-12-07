import { NO_BORDER, type Block, type BoxBorders, type BoxMargins, type TableBlock, type TableCell, type TableRow } from '../model';
import { el, type XmlElement } from '../xml';
import { hwpToTwips } from '../units';
import type { BlockScope, DocxWriterContext } from './context';
import { borderElement, marginsElement } from './table-props';

/** One `w:tc` to emit: a model cell, the continuation of a vertical merge, or a filler for a grid hole. */
interface CellSlot {
  col: number;
  colSpan: number;
  source: TableCell | null;
  vMerge: 'restart' | 'continue' | null;
}

const VERTICAL_ALIGN: Record<TableCell['verticalAlign'], string | null> = { top: null, center: 'center', bottom: 'bottom' };
const NO_BORDERS: BoxBorders = { top: NO_BORDER, bottom: NO_BORDER, left: NO_BORDER, right: NO_BORDER };

/** `w:tbl` with a fixed grid; vertical merges become restart/continue cells. */
export function writeTable(table: TableBlock, ctx: DocxWriterContext, scope: BlockScope): XmlElement {
  const columnCount = table.columnWidths.length;
  const origins: Array<{ cell: TableCell; lastRow: number }> = [];
  const rows = table.rows.map((row, rowIndex) => {
    const slots = rowSlots(row, rowIndex, origins, columnCount);
    for (const cell of row.cells) if (cell.rowSpan > 1) origins.push({ cell, lastRow: rowIndex + cell.rowSpan - 1 });
    return rowElement(row, slots, table, ctx, scope);
  });
  return el('w:tbl', {}, [
    tablePropertiesElement(table),
    el('w:tblGrid', {}, table.columnWidths.map((width) => el('w:gridCol', { 'w:w': Math.max(1, hwpToTwips(width)) }))),
    ...rows,
  ]);
}

function tablePropertiesElement(table: TableBlock): XmlElement {
  const width = table.columnWidths.reduce((sum, value) => sum + value, 0);
  const children: XmlElement[] = [
    el('w:tblStyle', { 'w:val': 'TableGrid' }),
    el('w:tblW', { 'w:w': hwpToTwips(width), 'w:type': 'dxa' }),
  ];
  if (table.align !== 'left') children.push(el('w:jc', { 'w:val': table.align }));
  if (table.align === 'left' && table.indentLeft !== 0) {
    children.push(el('w:tblInd', { 'w:w': hwpToTwips(table.indentLeft), 'w:type': 'dxa' }));
  }
  children.push(el('w:tblLayout', { 'w:type': 'fixed' }));
  children.push(marginsElement('w:tblCellMar', table.cellMargins));
  children.push(el('w:tblLook', { 'w:val': '0000', 'w:firstRow': 0, 'w:lastRow': 0, 'w:firstColumn': 0, 'w:lastColumn': 0, 'w:noHBand': 1, 'w:noVBand': 1 }));
  return el('w:tblPr', {}, children);
}

/** Cells of one row in grid order, adding continuation cells for merges from above and fillers for holes. */
function rowSlots(
  row: TableRow, rowIndex: number, origins: Array<{ cell: TableCell; lastRow: number }>, columnCount: number,
): CellSlot[] {
  const candidates: CellSlot[] = [
    ...origins.filter((origin) => origin.lastRow >= rowIndex)
      .map((origin) => ({ col: origin.cell.col, colSpan: origin.cell.colSpan, source: origin.cell, vMerge: 'continue' as const })),
    ...row.cells.map((cell) => ({ col: cell.col, colSpan: cell.colSpan, source: cell, vMerge: cell.rowSpan > 1 ? 'restart' as const : null })),
  ].sort((a, b) => a.col - b.col);
  const slots: CellSlot[] = [];
  let nextCol = 0;
  for (const candidate of candidates) {
    if (candidate.col < nextCol) continue;
    if (candidate.col > nextCol) slots.push({ col: nextCol, colSpan: candidate.col - nextCol, source: null, vMerge: null });
    const colSpan = Math.max(1, Math.min(candidate.colSpan, columnCount - candidate.col));
    slots.push({ ...candidate, colSpan });
    nextCol = candidate.col + colSpan;
  }
  if (nextCol < columnCount) slots.push({ col: nextCol, colSpan: columnCount - nextCol, source: null, vMerge: null });
  return slots;
}

function rowElement(
  row: TableRow, slots: CellSlot[], table: TableBlock, ctx: DocxWriterContext, scope: BlockScope,
): XmlElement {
  const trPr: XmlElement[] = [];
  if (row.height !== null && row.height > 0) {
    trPr.push(el('w:trHeight', { 'w:val': hwpToTwips(row.height), 'w:hRule': row.heightRule === 'exact' ? 'exact' : 'atLeast' }));
  }
  if (row.isHeader) trPr.push(el('w:tblHeader'));
  const cells = slots.map((slot) => cellElement(slot, table, ctx, scope));
  return el('w:tr', {}, [...(trPr.length > 0 ? [el('w:trPr', {}, trPr)] : []), ...cells]);
}

/** CT_TcPr order: tcW, gridSpan, vMerge, tcBorders, shd, tcMar, vAlign. */
function cellElement(slot: CellSlot, table: TableBlock, ctx: DocxWriterContext, scope: BlockScope): XmlElement {
  const cell = slot.source;
  const width = table.columnWidths.slice(slot.col, slot.col + slot.colSpan).reduce((sum, value) => sum + value, 0);
  const tcPr: XmlElement[] = [el('w:tcW', { 'w:w': hwpToTwips(width), 'w:type': 'dxa' })];
  if (slot.colSpan > 1) tcPr.push(el('w:gridSpan', { 'w:val': slot.colSpan }));
  if (slot.vMerge) tcPr.push(el('w:vMerge', slot.vMerge === 'restart' ? { 'w:val': 'restart' } : {}));
  tcPr.push(bordersElement(cell?.borders ?? NO_BORDERS));
  if (cell?.fill) tcPr.push(el('w:shd', { 'w:val': 'clear', 'w:color': 'auto', 'w:fill': cell.fill.replace(/^#/, '') }));
  const margins = cell && slot.vMerge !== 'continue' ? cellMargins(cell, table) : null;
  if (margins) tcPr.push(marginsElement('w:tcMar', margins));
  const vAlign = cell ? VERTICAL_ALIGN[cell.verticalAlign] : null;
  if (vAlign) tcPr.push(el('w:vAlign', { 'w:val': vAlign }));
  const blocks = cell && slot.vMerge !== 'continue' ? cell.blocks : [];
  return el('w:tc', {}, [el('w:tcPr', {}, tcPr), ...cellContent(blocks, ctx, scope)]);
}

function bordersElement(borders: BoxBorders): XmlElement {
  return el('w:tcBorders', {}, [
    borderElement('w:top', borders.top),
    borderElement('w:left', borders.left),
    borderElement('w:bottom', borders.bottom),
    borderElement('w:right', borders.right),
  ]);
}

/**
 * HWP ignores the space before the first / after the last paragraph of a cell
 * and the DOCX import folds that spacing into the cell margins; undo it here
 * so Word (which applies both) shows the same distance.
 */
function cellMargins(cell: TableCell, table: TableBlock): BoxMargins | null {
  const first = cell.blocks[0];
  const last = cell.blocks[cell.blocks.length - 1];
  const before = first?.kind === 'paragraph' ? first.para.spaceBefore : 0;
  const after = last?.kind === 'paragraph' ? last.para.spaceAfter : 0;
  if (cell.margins === null && before === 0 && after === 0) return null;
  const base = cell.margins ?? table.cellMargins;
  return { ...base, top: Math.max(0, base.top - before), bottom: Math.max(0, base.bottom - after) };
}

/** Cell content; Word requires every cell to end with a paragraph. */
function cellContent(blocks: Block[], ctx: DocxWriterContext, scope: BlockScope): XmlElement[] {
  const content = ctx.writeBlocks(blocks, { ...scope, inCell: true });
  if (content.length === 0 || content[content.length - 1].name !== 'w:p') content.push(el('w:p'));
  return content;
}
