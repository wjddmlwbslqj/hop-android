import { escapeXml } from '../../core/docx/xml';
import type { ZipEntryInput } from '../../core/docx/zip';
import { formatCellRef, formatRangeRef } from '../engine/cell-ref';
import { parseCellKey, type Workbook, type Worksheet } from '../engine/workbook-model';
import { buildCellXml, type CellWriteContext } from './xlsx-cell-write';
import { buildSheetCommentParts, type CommentCounters } from './xlsx-comments';
import { buildConditionalFormattingXml } from './xlsx-cond-format';
import { buildSheetChartParts, type ChartPartCounters } from './xlsx-chart-parts';
import type { StyleBook } from './xlsx-styles-write';
import { buildDataValidationsXml } from './xlsx-validation';

const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const REL_TYPE_BASE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT_WORKSHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
const encoder = new TextEncoder();

/** Default column width written for a hidden column (Excel keeps the width of a hidden column; HOP does not store it). */
const HIDDEN_COL_WIDTH_CHARS = '8.43';

export interface SheetWriteContext {
  wb: Workbook;
  sheetIndex: number;
  safeNames: readonly string[];
  styles: StyleBook;
  cells: CellWriteContext;
  chartCounters: ChartPartCounters;
  commentCounters: CommentCounters;
}

export interface WrittenSheet {
  entries: ZipEntryInput[];
  overrides: string[];
  defaults: string[];
}

function rowsXml(sheet: Worksheet, ctx: SheetWriteContext): string {
  const rowMap = new Map<number, Array<{ col: number; key: string }>>();
  for (const key of Object.keys(sheet.cells)) {
    const pos = parseCellKey(key);
    if (!pos) continue;
    const list = rowMap.get(pos.row) ?? [];
    list.push({ col: pos.col, key });
    rowMap.set(pos.row, list);
  }
  // rows that only carry a height / are hidden still need a <row>
  for (const rowKey of Object.keys(sheet.rowHeights)) {
    const row = Number(rowKey);
    if (Number.isInteger(row) && row >= 0 && !rowMap.has(row)) rowMap.set(row, []);
  }
  return [...rowMap.entries()]
    .sort((a, b) => a[0] - b[0])
    .map(([rowIdx, cols]) => {
      cols.sort((a, b) => a.col - b.col);
      const cellsXml = cols
        .map(({ col, key }) => {
          const styleId = ctx.styles.cellStyleIndex.get(`${ctx.sheetIndex}:${key}`);
          return buildCellXml(formatCellRef(rowIdx, col), styleId === undefined ? '' : ` s="${styleId}"`, sheet.cells[key], ctx.cells);
        })
        .join('');
      const height = sheet.rowHeights[rowIdx];
      const heightAttr = height === 0 ? ' hidden="1"' : height ? ` ht="${((height * 72) / 96).toFixed(1)}" customHeight="1"` : '';
      return `<row r="${rowIdx + 1}"${heightAttr}>${cellsXml}</row>`;
    })
    .join('');
}

function colsXml(sheet: Worksheet): string {
  const entries = Object.entries(sheet.colWidths)
    .map(([colStr, px]) => ({ col: Number(colStr) + 1, px }))
    .filter((entry) => Number.isFinite(entry.col) && entry.col >= 1)
    .sort((a, b) => a.col - b.col);
  if (entries.length === 0) return '';
  const body = entries
    .map(({ col, px }) =>
      px === 0
        ? `<col min="${col}" max="${col}" width="${HIDDEN_COL_WIDTH_CHARS}" hidden="1" customWidth="1"/>`
        : `<col min="${col}" max="${col}" width="${Math.max(4, px / 8).toFixed(2)}" customWidth="1"/>`,
    )
    .join('');
  return `<cols>${body}</cols>`;
}

function sheetViewsXml(sheet: Worksheet): string {
  let freeze = '';
  if (sheet.freeze && (sheet.freeze.row > 0 || sheet.freeze.col > 0)) {
    const { row, col } = sheet.freeze;
    const activePane = row > 0 && col > 0 ? 'bottomRight' : row > 0 ? 'bottomLeft' : 'topRight';
    freeze =
      `<pane ${col > 0 ? `xSplit="${col}" ` : ''}${row > 0 ? `ySplit="${row}" ` : ''}` +
      `topLeftCell="${formatCellRef(row, col)}" activePane="${activePane}" state="frozen"/>`;
  }
  return `<sheetViews><sheetView workbookViewId="0"${sheet.showGridlines === false ? ' showGridLines="0"' : ''}>${freeze}</sheetView></sheetViews>`;
}

function mergesXml(sheet: Worksheet): string {
  if (sheet.merges.length === 0) return '';
  const cells = sheet.merges.map((m) => `<mergeCell ref="${formatRangeRef(m.startRow, m.startCol, m.endRow, m.endCol)}"/>`).join('');
  return `<mergeCells count="${sheet.merges.length}">${cells}</mergeCells>`;
}

function autoFilterXml(sheet: Worksheet): string {
  if (!sheet.filter) return '';
  const { startRow, startCol, endRow, endCol } = sheet.filter.range;
  return `<autoFilter ref="${formatRangeRef(startRow, startCol, endRow, endCol)}"/>`;
}

function relationshipsXml(rels: Array<{ id: string; type: string; target: string }>): string {
  const body = rels.map((r) => `<Relationship Id="${r.id}" Type="${REL_TYPE_BASE}/${r.type}" Target="${escapeXml(r.target)}"/>`).join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${REL_NS}">${body}</Relationships>`;
}

/** `xl/worksheets/sheetN.xml` (+ its rels, drawing / chart and comment parts). Element order follows CT_Worksheet. */
export function buildSheetParts(ctx: SheetWriteContext): WrittenSheet {
  const sheet = ctx.wb.sheets[ctx.sheetIndex];
  const sheetNumber = ctx.sheetIndex + 1;
  const sheetFile = `xl/worksheets/sheet${sheetNumber}.xml`;

  const chartParts = buildSheetChartParts(ctx.wb, ctx.sheetIndex, ctx.safeNames, ctx.chartCounters);
  const commentParts = buildSheetCommentParts(sheet, ctx.commentCounters, chartParts.rels.length + 1);
  const rels = [...chartParts.rels, ...commentParts.rels];

  const xml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL_TYPE_BASE}">` +
    `${sheetViewsXml(sheet)}${colsXml(sheet)}<sheetData>${rowsXml(sheet, ctx)}</sheetData>` +
    `${autoFilterXml(sheet)}${mergesXml(sheet)}` +
    `${buildConditionalFormattingXml(sheet.conditionalRules, ctx.styles)}${buildDataValidationsXml(sheet.validations)}` +
    `${chartParts.drawingElement}${commentParts.legacyElement}</worksheet>`;

  const entries: ZipEntryInput[] = [{ name: sheetFile, data: encoder.encode(xml) }, ...chartParts.entries, ...commentParts.entries];
  if (rels.length > 0) {
    entries.push({ name: `xl/worksheets/_rels/sheet${sheetNumber}.xml.rels`, data: encoder.encode(relationshipsXml(rels)) });
  }
  return {
    entries,
    overrides: [`<Override PartName="/${sheetFile}" ContentType="${CT_WORKSHEET}"/>`, ...chartParts.overrides, ...commentParts.overrides],
    defaults: commentParts.defaults,
  };
}
