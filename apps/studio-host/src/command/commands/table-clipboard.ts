/**
 * Plain-text (TSV) and HTML clipboard payloads for table cells, so that other apps receive the
 * table's contents instead of a placeholder.
 */

export type CellPathEntry = {
  controlIndex: number;
  cellIndex: number;
  cellParaIndex: number;
};

export type TableLikeRef = {
  sec: number;
  ppi: number;
  ci: number;
  cellPath?: CellPathEntry[];
};

export type CellBbox = {
  cellIdx: number;
  row: number;
  col: number;
  rowSpan?: number;
  colSpan?: number;
};

export type TablePayload = { tsv: string; html: string };

type WasmLike = Record<string, unknown>;

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function withCellPathTarget(cellPath: CellPathEntry[], cellIndex: number, cellParaIndex = 0): CellPathEntry[] {
  const head = cellPath.slice(0, -1);
  const last = cellPath[cellPath.length - 1];
  return [...head, { ...last, cellIndex, cellParaIndex }];
}

function isNestedTable(ctx: TableLikeRef): boolean {
  return Boolean(ctx.cellPath && ctx.cellPath.length > 1);
}

function readNestedCellText(wasm: WasmLike, ctx: TableLikeRef, cellIdx: number): string {
  const countFn = wasm.getCellParagraphCountByPath as Function | undefined;
  const lenFn = wasm.getCellParagraphLengthByPath as Function | undefined;
  const textFn = wasm.getTextInCellByPath as Function | undefined;
  if (!countFn || !lenFn || !textFn) return '';
  const count = Number(countFn.call(wasm, ctx.sec, ctx.ppi, JSON.stringify(withCellPathTarget(ctx.cellPath!, cellIdx))));
  const lines: string[] = [];
  for (let p = 0; p < count; p += 1) {
    const pathJson = JSON.stringify(withCellPathTarget(ctx.cellPath!, cellIdx, p));
    const len = Number(lenFn.call(wasm, ctx.sec, ctx.ppi, pathJson));
    lines.push(len > 0 ? String(textFn.call(wasm, ctx.sec, ctx.ppi, pathJson, 0, len) ?? '') : '');
  }
  return lines.join('\n');
}

export function readCellText(wasm: WasmLike, ctx: TableLikeRef, cellIdx: number): string {
  if (isNestedTable(ctx)) return readNestedCellText(wasm, ctx, cellIdx);
  const countFn = wasm.getCellParagraphCount as Function | undefined;
  const lenFn = wasm.getCellParagraphLength as Function | undefined;
  const textFn = wasm.getTextInCell as Function | undefined;
  if (!countFn || !lenFn || !textFn) return '';
  const count = Number(countFn.call(wasm, ctx.sec, ctx.ppi, ctx.ci, cellIdx));
  const lines: string[] = [];
  for (let p = 0; p < count; p += 1) {
    const len = Number(lenFn.call(wasm, ctx.sec, ctx.ppi, ctx.ci, cellIdx, p));
    lines.push(len > 0 ? String(textFn.call(wasm, ctx.sec, ctx.ppi, ctx.ci, cellIdx, p, 0, len) ?? '') : '');
  }
  return lines.join('\n');
}

/** Every cell of the table once (a merged cell can be reported for several grid positions). */
export function readTableCells(wasm: WasmLike, ctx: TableLikeRef): CellBbox[] {
  const byPath = wasm.getTableCellBboxesByPath as Function | undefined;
  const byIndex = wasm.getTableCellBboxes as Function | undefined;
  let bboxes: CellBbox[] = [];
  try {
    bboxes = (isNestedTable(ctx)
      ? byPath?.call(wasm, ctx.sec, ctx.ppi, JSON.stringify(ctx.cellPath))
      : byIndex?.call(wasm, ctx.sec, ctx.ppi, ctx.ci)) ?? [];
  } catch {
    bboxes = [];
  }
  const unique = new Map<number, CellBbox>();
  for (const bbox of bboxes) if (!unique.has(bbox.cellIdx)) unique.set(bbox.cellIdx, bbox);
  return [...unique.values()];
}

export function buildTableBlockPayload(cellsByRow: Map<number, Array<CellBbox & { text: string }>>): TablePayload {
  const sortedRows = [...cellsByRow.keys()].sort((a, b) => a - b);
  const tsvRows: string[] = [];
  const htmlRows: string[] = [];
  for (const row of sortedRows) {
    const cols = [...(cellsByRow.get(row) ?? [])].sort((a, b) => a.col - b.col);
    tsvRows.push(cols.map((cell) => cell.text.replace(/\r?\n/g, ' ')).join('\t'));
    const htmlCells = cols.map((cell) => {
      const colAttr = (cell.colSpan ?? 1) > 1 ? ` colspan="${cell.colSpan}"` : '';
      const rowAttr = (cell.rowSpan ?? 1) > 1 ? ` rowspan="${cell.rowSpan}"` : '';
      return `<td${colAttr}${rowAttr}>${escapeHtml(cell.text).replace(/\r?\n/g, '<br>')}</td>`;
    });
    htmlRows.push(`<tr>${htmlCells.join('')}</tr>`);
  }
  return {
    tsv: tsvRows.join('\n'),
    html: `<table><tbody>${htmlRows.join('')}</tbody></table>`,
  };
}

export function groupCellsByRow(
  wasm: WasmLike,
  ctx: TableLikeRef,
  cells: CellBbox[],
): Map<number, Array<CellBbox & { text: string }>> {
  const cellsByRow = new Map<number, Array<CellBbox & { text: string }>>();
  for (const cell of cells) {
    const list = cellsByRow.get(cell.row) ?? [];
    list.push({ ...cell, text: readCellText(wasm, ctx, cell.cellIdx) });
    cellsByRow.set(cell.row, list);
  }
  return cellsByRow;
}

/** TSV + HTML for a whole table (object selection); null when the cells cannot be read. */
export function buildWholeTablePayload(wasm: WasmLike, ref: TableLikeRef): TablePayload | null {
  const cells = readTableCells(wasm, ref);
  if (cells.length === 0) return null;
  return buildTableBlockPayload(groupCellsByRow(wasm, ref, cells));
}
