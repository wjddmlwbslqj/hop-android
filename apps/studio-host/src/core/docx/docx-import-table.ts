import { codePointLength } from '../text-units';
import type { DocxParagraph, DocxTable, DocxTableCell } from './docx-model';
import { buildCharFormatPayload, buildParaFormatPayload, type ImportFormatContext } from './docx-import-format';

interface TableAnchor {
  para: number;
  control: number;
}

function cellProperties(cell: DocxTableCell): Record<string, unknown> {
  const payload: Record<string, unknown> = {};
  if (cell.fillColor) {
    payload.fillType = 'solid';
    payload.fillColor = cell.fillColor;
  }
  if (cell.verticalAlign) {
    payload.verticalAlign = cell.verticalAlign === 'top' ? 0 : cell.verticalAlign === 'center' ? 1 : 2;
  }
  return payload;
}

function paragraphLength(paragraph: DocxParagraph): number {
  return paragraph.runs.reduce((sum, run) => sum + codePointLength(run.text), 0);
}

function populateCellParagraph(
  ctx: ImportFormatContext,
  anchor: TableAnchor,
  cellIdx: number,
  index: number,
  paragraph: DocxParagraph,
  inheritedShape: string | null,
): string {
  const { doc } = ctx;
  const shape = JSON.stringify(buildParaFormatPayload(ctx, paragraph.style));
  if (shape !== inheritedShape) doc.applyParaFormatInCell(0, anchor.para, anchor.control, cellIdx, index, shape);
  let offset = 0;
  for (const run of paragraph.runs) {
    if (!run.text) continue;
    const length = codePointLength(run.text);
    doc.insertTextInCell(0, anchor.para, anchor.control, cellIdx, index, offset, run.text);
    doc.applyCharFormatInCell(
      0,
      anchor.para,
      anchor.control,
      cellIdx,
      index,
      offset,
      offset + length,
      JSON.stringify(buildCharFormatPayload(ctx, run.style)),
    );
    offset += length;
  }
  return shape;
}

function populateCell(ctx: ImportFormatContext, anchor: TableAnchor, cellIdx: number, cell: DocxTableCell): void {
  const { doc } = ctx;
  const props = cellProperties(cell);
  if (Object.keys(props).length > 0 && typeof doc.setCellProperties === 'function') {
    doc.setCellProperties(0, anchor.para, anchor.control, cellIdx, JSON.stringify(props));
  }
  let previousShape: string | null = null;
  for (let p = 0; p < cell.paragraphs.length; p += 1) {
    if (p > 0) {
      // a paragraph split off the previous one inherits its paragraph shape
      doc.splitParagraphInCell(0, anchor.para, anchor.control, cellIdx, p - 1, paragraphLength(cell.paragraphs[p - 1]));
    }
    previousShape = populateCellParagraph(ctx, anchor, cellIdx, p, cell.paragraphs[p], p > 0 ? previousShape : null);
  }
}

/** Create `table` at paragraph `anchorParaIdx` and fill it; returns the index of the paragraph after the table. */
export function populateTable(ctx: ImportFormatContext, anchorParaIdx: number, table: DocxTable): number {
  const { doc } = ctx;
  const rowCount = table.rows.length;
  const colCount = Math.max(0, ...table.rows.map((row) => row.cells.length));
  if (rowCount === 0 || colCount === 0) return anchorParaIdx + 1;

  const created = JSON.parse(doc.createTable(0, anchorParaIdx, 0, rowCount, colCount)) as {
    paraIdx?: number;
    controlIdx?: number;
  };
  const anchor: TableAnchor = { para: created.paraIdx ?? anchorParaIdx, control: created.controlIdx ?? 0 };

  for (let r = 0; r < rowCount; r += 1) {
    const row = table.rows[r];
    for (let c = 0; c < row.cells.length; c += 1) {
      const cell = row.cells[c];
      if (cell.mergedSkip || (cell.colSpan <= 1 && cell.rowSpan <= 1)) continue;
      const endRow = Math.min(rowCount - 1, r + cell.rowSpan - 1);
      const endCol = Math.min(colCount - 1, c + cell.colSpan - 1);
      doc.mergeTableCells(0, anchor.para, anchor.control, r, c, endRow, endCol);
    }
  }

  const bboxes = JSON.parse(doc.getTableCellBboxes(0, anchor.para, anchor.control)) as Array<{
    cellIdx: number;
    row: number;
    col: number;
  }>;
  const cellIndexAt = new Map<string, number>();
  for (const box of bboxes) cellIndexAt.set(`${box.row}:${box.col}`, box.cellIdx);

  for (let r = 0; r < rowCount; r += 1) {
    const row = table.rows[r];
    for (let c = 0; c < row.cells.length; c += 1) {
      const cell = row.cells[c];
      if (cell.mergedSkip) continue;
      const cellIdx = cellIndexAt.get(`${r}:${c}`);
      if (cellIdx !== undefined) populateCell(ctx, anchor, cellIdx, cell);
    }
  }
  return anchor.para + 1;
}
