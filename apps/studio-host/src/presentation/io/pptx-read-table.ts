/**
 * `a:tbl` -> table element for the PPTX reader (pure).
 *
 * Cell text keeps its line breaks (one `a:p` per line), the header / banded-row flags and the border colour come from the
 * file, and merged cells (which the table model can not hold) are counted so the import can say so.
 */
import { attr, childElements, firstChild, findDescendants, type XmlElement } from '../../core/docx/xml';
import { createTableElement, emuToPt, type SlideTableCell, type SlideTableRow, type TableElement } from '../model/slide-model';
import { withElementMarker } from './pptx-hop-ext';
import { readBox, type BoxTransform, type ReadContext } from './pptx-read-context';
import { readFill } from './pptx-read-fill';
import { resolveColor } from './pptx-read-color';
import { isOn, paragraphText, parseAlign } from './pptx-read-text';

const MIN_ROW_PT = 10;
const MIN_COL_PT = 20;
const DEFAULT_BORDER = '#CBD5E1';
const FALLBACK_TEXT = '#1E293B';
const BORDERS = ['lnL', 'lnR', 'lnT', 'lnB'] as const;

const round2 = (value: number): number => Math.round(value * 100) / 100;
const emuPt = (raw: string | undefined, fallback: number): number => {
  const n = Number.parseFloat(raw ?? '');
  return emuToPt(Number.isFinite(n) && n > 0 ? n : fallback);
};

function isMerged(tc: XmlElement): boolean {
  return Number(attr(tc, 'gridSpan')) > 1 || Number(attr(tc, 'rowSpan')) > 1 || isOn(attr(tc, 'hMerge')) || isOn(attr(tc, 'vMerge'));
}

function readCell(tc: XmlElement, ctx: ReadContext): SlideTableCell {
  const tcPr = firstChild(tc, 'tcPr');
  const body = firstChild(tc, 'txBody');
  const paragraphs = childElements(body, 'p');
  const firstRPr = findDescendants(paragraphs[0], 'rPr')[0];
  const fill = readFill(tcPr, ctx.scheme);
  const color = resolveColor(firstChild(firstRPr, 'solidFill'), ctx.scheme)?.hex;
  return {
    text: paragraphs.map(paragraphText).join('\n'),
    ...(fill?.kind === 'solid' ? { fill: fill.color } : {}),
    color: color ?? ctx.scheme.get('tx1') ?? FALLBACK_TEXT,
    bold: isOn(attr(firstRPr, 'b')),
    align: parseAlign(attr(firstChild(paragraphs[0], 'pPr'), 'algn')),
  };
}

function borderColorOf(tbl: XmlElement, ctx: ReadContext): string {
  const tcPr = firstChild(firstChild(firstChild(tbl, 'tr'), 'tc'), 'tcPr');
  for (const side of BORDERS) {
    const color = resolveColor(firstChild(firstChild(tcPr, side), 'solidFill'), ctx.scheme)?.hex;
    if (color) return color;
  }
  return DEFAULT_BORDER;
}

/** The table element of a `graphicFrame` whose `a:tbl` is `tbl`, or null for a table without rows. */
export function readTable(frame: XmlElement, tbl: XmlElement, ctx: ReadContext, tf: BoxTransform, zIndex: number): TableElement | null {
  const trs = childElements(tbl, 'tr');
  if (trs.length === 0) return null;
  const rows: SlideTableRow[] = trs.map((tr) => ({
    height: Math.max(MIN_ROW_PT, round2(emuPt(attr(tr, 'h'), 457200))),
    cells: childElements(tr, 'tc').map((tc) => readCell(tc, ctx)),
  }));
  if (trs.some((tr) => childElements(tr, 'tc').some(isMerged))) ctx.report.mergedTables += 1;
  const colWidths = childElements(firstChild(tbl, 'tblGrid'), 'gridCol').map((col) => Math.max(MIN_COL_PT, round2(emuPt(attr(col, 'w'), 1270000))));
  const tblPr = firstChild(tbl, 'tblPr');
  const base = createTableElement([[]], ctx.theme, {
    ...readBox(firstChild(frame, 'xfrm'), tf),
    headerRow: isOn(attr(tblPr, 'firstRow')),
    stripedRows: isOn(attr(tblPr, 'bandRow')),
    borderColor: borderColorOf(tbl, ctx),
  });
  const cNvPr = firstChild(firstChild(frame, 'nvGraphicFramePr'), 'cNvPr');
  const name = attr(cNvPr, 'name');
  const table: TableElement = {
    ...base,
    zIndex,
    ...(name ? { name } : {}),
    rows,
    colWidths: colWidths.length > 0 ? colWidths : [120],
  };
  return withElementMarker(table, cNvPr);
}
