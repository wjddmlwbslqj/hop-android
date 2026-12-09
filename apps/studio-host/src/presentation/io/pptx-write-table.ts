/**
 * Slide table -> `p:graphicFrame` with an `a:tbl` (pure).
 *
 * PowerPoint needs at least one row and exactly as many `a:tc` per row as there are `a:gridCol`: a ragged or empty model
 * table is padded (never dropped, never written short). Cell text is split into one `a:p` per line (an LF inside `a:t`
 * is not a line break), and the text size is the size HOP draws table text at (`TABLE_FONT_SIZE`), so the file looks
 * like the editor.
 */
import { escapeXml } from '../../core/docx/xml';
import type { SlideTableCell, TableElement, TextAlign } from '../model/slide-model';
import { TABLE_FONT_SIZE } from '../ui/slide-table-layout';
import { cNvPrXml, xfrmXml } from './pptx-write-shapes';
import { clamp, emu, finiteOr, fontHundredths, solidFillXml } from './pptx-write-fill';

const ALGN: Readonly<Record<TextAlign, string>> = { left: 'l', center: 'ctr', right: 'r' };
const MIN_COL_PT = 20;
const MIN_ROW_PT = 10;
const DEFAULT_ROW_PT = 42;
const MAX_COLUMNS = 63;
const BORDERS = ['lnL', 'lnR', 'lnT', 'lnB'] as const;

function columnWidths(el: TableElement, cols: number): number[] {
  const given = Array.from({ length: cols }, (_v, i) => el.colWidths[i]).map((w) => (typeof w === 'number' && Number.isFinite(w) && w > 0 ? w : 0));
  const missing = given.filter((w) => w === 0).length;
  const known = given.reduce((a, b) => a + b, 0);
  const share = missing > 0 ? Math.max(MIN_COL_PT, (finiteOr(el.w, cols * 120) - known) / missing) : 0;
  return given.map((w) => Math.max(MIN_COL_PT, w > 0 ? w : share));
}

function cellXml(cell: SlideTableCell | undefined, borderHex: string): string {
  const align = cell?.align && Object.hasOwn(ALGN, cell.align) ? ALGN[cell.align] : 'ctr';
  const fill = cell?.fill ? solidFillXml(cell.fill, 'FFFFFF') : '<a:noFill/>';
  const rPr =
    `<a:rPr lang="ko-KR" sz="${fontHundredths(TABLE_FONT_SIZE)}"${cell?.bold ? ' b="1"' : ''}>` +
    `${solidFillXml(cell?.color, '1E293B')}<a:latin typeface="맑은 고딕"/><a:ea typeface="맑은 고딕"/></a:rPr>`;
  const lines = String(cell?.text ?? '').split(/\r\n|\r|\n/);
  const paragraphs = lines
    .map((line) => `<a:p><a:pPr algn="${align}"/><a:r>${rPr}<a:t>${escapeXml(line)}</a:t></a:r></a:p>`)
    .join('');
  const borders = BORDERS.map((ln) => `<a:${ln} w="12700">${solidFillXml(borderHex, 'CBD5E1')}</a:${ln}>`).join('');
  return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${paragraphs}</a:txBody><a:tcPr anchor="ctr">${borders}${fill}</a:tcPr></a:tc>`;
}

export function serializeTableElement(el: TableElement, spId: number): string {
  const rows = el.rows.length > 0 ? el.rows : [{ cells: [] }];
  const cols = clamp(Math.max(1, el.colWidths.length, ...rows.map((row) => row.cells.length)), 1, MAX_COLUMNS);
  const grid = columnWidths(el, cols).map((w) => `<a:gridCol w="${emu(w)}"/>`).join('');
  const borderHex = el.borderColor;
  const body = rows
    .map((row) => {
      const cells = Array.from({ length: cols }, (_v, c) => cellXml(row.cells[c], borderHex)).join('');
      return `<a:tr h="${emu(Math.max(MIN_ROW_PT, finiteOr(row.height, DEFAULT_ROW_PT)))}">${cells}</a:tr>`;
    })
    .join('');
  const flags = `firstRow="${el.headerRow === false ? 0 : 1}" bandRow="${el.stripedRows === false ? 0 : 1}"`;
  return (
    `<p:graphicFrame><p:nvGraphicFramePr>${cNvPrXml(el, spId)}<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
    `${xfrmXml(el, 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">` +
    `<a:tbl><a:tblPr ${flags}/><a:tblGrid>${grid}</a:tblGrid>${body}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  );
}
