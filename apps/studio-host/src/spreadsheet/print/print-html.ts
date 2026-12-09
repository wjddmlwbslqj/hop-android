import type { RangeCoord } from '../engine/cell-ref';
import { normalizeCssColor } from '../transfer/colors';
import type { TransferCell } from '../transfer/types';
import { round } from './print-metrics';

/** Escapes text for HTML text and attribute positions and strips control characters. */
export function escapeHtml(text: string): string {
  // eslint-disable-next-line no-control-regex
  return text.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

export interface CellRenderOptions {
  gridlines: boolean;
  fontPt: number;
}

const ALIGNS = new Set(['left', 'center', 'right']);
const GRID_BORDER = '0.25pt solid #9ca3af';

/** Inline style of one cell. Only whitelisted values and normalized colors reach the string. */
export function cellStyle(cell: TransferCell, opts: CellRenderOptions): string {
  const decorations = [cell.underline ? 'underline' : '', cell.strike ? 'line-through' : ''].filter(Boolean);
  const bg = normalizeCssColor(cell.bg);
  const color = normalizeCssColor(cell.color);
  const parts = [
    `text-align:${cell.align && ALIGNS.has(cell.align) ? cell.align : 'left'}`,
    'vertical-align:top',
    'padding:1mm 1.1mm',
    `font-size:${round(opts.fontPt)}pt`,
    `font-weight:${cell.bold ? 700 : 400}`,
    'white-space:pre-wrap',
    'overflow-wrap:anywhere',
    'overflow:hidden',
    ...(cell.italic ? ['font-style:italic'] : []),
    ...(decorations.length > 0 ? [`text-decoration:${decorations.join(' ')}`] : []),
    ...(bg ? [`background-color:${bg}`] : []),
    ...(color ? [`color:${color}`] : []),
    ...(opts.gridlines ? [`border:${GRID_BORDER}`] : []),
  ];
  return parts.join(';');
}

export interface RowSpanInfo {
  anchors: Map<string, { rowSpan: number; colSpan: number }>;
  covered: Set<string>;
}

/** Merges that lie completely inside rows [startRow, endRow], re-based to the section. */
export function sectionSpans(merges: readonly RangeCoord[], startRow: number, endRow: number): RowSpanInfo {
  const anchors = new Map<string, { rowSpan: number; colSpan: number }>();
  const covered = new Set<string>();
  for (const m of merges) {
    if (m.startRow < startRow || m.endRow > endRow) continue;
    const r0 = m.startRow - startRow;
    anchors.set(`${r0}:${m.startCol}`, {
      rowSpan: m.endRow - m.startRow + 1,
      colSpan: m.endCol - m.startCol + 1,
    });
    for (let r = m.startRow; r <= m.endRow; r += 1) {
      for (let c = m.startCol; c <= m.endCol; c += 1) {
        if (r !== m.startRow || c !== m.startCol) covered.add(`${r - startRow}:${c}`);
      }
    }
  }
  return { anchors, covered };
}

export interface SectionInput {
  cells: readonly (readonly TransferCell[])[];
  rowHeightsMm: readonly number[];
  startRow: number;
  endRow: number;
  merges: readonly RangeCoord[];
  tag: 'th' | 'td';
}

/** `<tr>` markup for rows [startRow, endRow] (inclusive). */
export function renderRows(input: SectionInput, opts: CellRenderOptions): string {
  const spans = sectionSpans(input.merges, input.startRow, input.endRow);
  const out: string[] = [];
  for (let r = input.startRow; r <= input.endRow; r += 1) {
    const local = r - input.startRow;
    const tds: string[] = [];
    input.cells[r].forEach((cell, c) => {
      if (spans.covered.has(`${local}:${c}`)) return;
      const span = spans.anchors.get(`${local}:${c}`);
      const attrs = [
        input.tag === 'th' ? ' scope="col"' : '',
        span && span.colSpan > 1 ? ` colspan="${span.colSpan}"` : '',
        span && span.rowSpan > 1 ? ` rowspan="${span.rowSpan}"` : '',
      ].join('');
      tds.push(`<${input.tag}${attrs} style="${cellStyle(cell, opts)}">${escapeHtml(cell.text)}</${input.tag}>`);
    });
    const height = `height:${round(input.rowHeightsMm[r] ?? 6)}mm`;
    out.push(`<tr style="break-inside:avoid;page-break-inside:avoid;${height}">${tds.join('')}</tr>`);
  }
  return out.join('');
}
