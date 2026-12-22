import { shiftFormulaRefs, type RangeCoord } from '../engine/cell-ref';
import { getCell, parseTsvClipboard, type CellData, type CellStyle, type Worksheet } from '../engine/workbook-model';

/**
 * Sheet clipboard payloads. A copy writes three things: TSV text (`text/plain`, what other apps read), an
 * HTML table with the visible text and basic styles (`text/html`, for word processors and other
 * spreadsheets) and, inside that table, an app-private attribute with the raw inputs (formulas) and the
 * cell styles. A paste inside HOP reads the private payload back, so formulas and styles survive; the
 * relative references of a copied formula are shifted by the paste offset like the official apps do
 * (a cut keeps them as written). Everything here is pure; the DOM glue lives in sheet-clipboard-events.ts.
 */

export const CLIP_ATTR = 'data-hop-sheet-clip';

export interface ClipCell {
  raw: string;
  style?: CellStyle;
}

export interface SheetClip {
  v: 1;
  /** Top-left cell of the copied range (formulas shift by the distance from here). */
  origin: { row: number; col: number };
  cut: boolean;
  cells: ClipCell[][];
}

export interface ClipPayload {
  tsv: string;
  html: string;
  clip: SheetClip;
}

export interface PasteCell {
  row: number;
  col: number;
  raw: string;
  style?: CellStyle;
}

export interface PastePlan {
  cells: PasteCell[];
  rows: number;
  cols: number;
  /** Part of the source fell outside the grid and was dropped. */
  clamped: boolean;
}

function escapeHtml(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

const SAFE_COLOR = /^#[0-9a-f]{3,8}$/i;

function cellCss(style: CellStyle | undefined): string {
  if (!style) return '';
  const parts: string[] = [];
  if (style.bold) parts.push('font-weight:bold');
  if (style.italic) parts.push('font-style:italic');
  if (style.underline) parts.push('text-decoration:underline');
  if (style.color && SAFE_COLOR.test(style.color)) parts.push(`color:${style.color}`);
  if (style.bg && SAFE_COLOR.test(style.bg)) parts.push(`background-color:${style.bg}`);
  return parts.join(';');
}

export function buildClipPayload(
  sheet: Worksheet,
  range: RangeCoord,
  displayText: (cell: CellData | undefined) => string,
  cut = false,
): ClipPayload {
  const textRows: string[] = [];
  const htmlRows: string[] = [];
  const cells: ClipCell[][] = [];
  for (let r = range.startRow; r <= range.endRow; r += 1) {
    const texts: string[] = [];
    const tds: string[] = [];
    const row: ClipCell[] = [];
    for (let c = range.startCol; c <= range.endCol; c += 1) {
      const cell = getCell(sheet, r, c);
      const text = displayText(cell);
      texts.push(text.replace(/[\t\r\n]/g, ' '));
      const css = cellCss(cell?.style);
      tds.push(`<td${css ? ` style="${css}"` : ''}>${escapeHtml(text)}</td>`);
      row.push(cell?.style ? { raw: cell.raw, style: { ...cell.style } } : { raw: cell?.raw ?? '' });
    }
    textRows.push(texts.join('\t'));
    htmlRows.push(`<tr>${tds.join('')}</tr>`);
    cells.push(row);
  }
  const clip: SheetClip = { v: 1, origin: { row: range.startRow, col: range.startCol }, cut, cells };
  const attr = encodeURIComponent(JSON.stringify(clip));
  const html = `<table ${CLIP_ATTR}="${attr}">${htmlRows.join('')}</table>`;
  return { tsv: textRows.join('\n'), html, clip };
}

const STYLE_TYPES: Record<string, 'string' | 'number' | 'boolean'> = {
  fontFamily: 'string', fontSizePt: 'number', bold: 'boolean', italic: 'boolean', underline: 'boolean',
  strikethrough: 'boolean', color: 'string', bg: 'string', hAlign: 'string', vAlign: 'string', wrap: 'boolean', numFmt: 'string',
};
const ALIGN: Record<string, readonly string[]> = { hAlign: ['left', 'center', 'right'], vAlign: ['top', 'middle', 'bottom'] };
const BORDER_STYLES = ['thin', 'medium', 'double'];

/** Excel's own font size range; NaN / Infinity from a forged payload are dropped. */
function clampFontSize(pt: number): number | null {
  return Number.isFinite(pt) ? Math.min(409, Math.max(1, pt)) : null;
}

function sanitizeBorders(value: unknown): CellStyle['borders'] | undefined {
  if (!value || typeof value !== 'object') return undefined;
  const out: NonNullable<CellStyle['borders']> = {};
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const b = (value as Record<string, { style?: unknown; color?: unknown } | undefined>)[side];
    if (!b || !BORDER_STYLES.includes(String(b.style))) continue;
    out[side] = { style: b.style as 'thin', ...(typeof b.color === 'string' && SAFE_COLOR.test(b.color) ? { color: b.color } : {}) };
  }
  return Object.keys(out).length ? out : undefined;
}

/** Keeps only known style keys with the right value types: clipboard HTML can come from anywhere. */
function sanitizeStyle(value: unknown): CellStyle | undefined {
  if (!value || typeof value !== 'object') return undefined;
  const out: Record<string, unknown> = {};
  for (const [key, type] of Object.entries(STYLE_TYPES)) {
    const v = (value as Record<string, unknown>)[key];
    if (typeof v !== type || (ALIGN[key] && !ALIGN[key].includes(v as string))) continue;
    if ((key === 'color' || key === 'bg') && !SAFE_COLOR.test(v as string)) continue;
    out[key] = key === 'fontSizePt' ? clampFontSize(v as number) : v;
  }
  if (out.fontSizePt === null) delete out.fontSizePt;
  const borders = sanitizeBorders((value as Record<string, unknown>).borders);
  if (borders) out.borders = borders;
  return Object.keys(out).length ? (out as CellStyle) : undefined;
}

function sanitizeClip(value: unknown): SheetClip | null {
  const v = value as Partial<SheetClip> | null;
  if (!v || v.v !== 1 || !Array.isArray(v.cells)) return null;
  const row = Number(v.origin?.row);
  const col = Number(v.origin?.col);
  if (!Number.isInteger(row) || !Number.isInteger(col) || row < 0 || col < 0) return null;
  const cells: ClipCell[][] = [];
  for (const line of v.cells) {
    if (!Array.isArray(line)) return null;
    cells.push(line.map((cell: unknown) => {
      const raw = (cell as ClipCell | null)?.raw;
      const style = sanitizeStyle((cell as ClipCell | null)?.style);
      return { raw: typeof raw === 'string' ? raw : '', ...(style ? { style } : {}) };
    }));
  }
  return { v: 1, origin: { row, col }, cut: v.cut === true, cells };
}

/** The private payload of an HTML clipboard item written by HOP, or null for foreign HTML. */
export function readClipFromHtml(html: string | null | undefined): SheetClip | null {
  if (!html) return null;
  const match = new RegExp(`${CLIP_ATTR}="([^"]*)"`).exec(html);
  if (!match) return null;
  try {
    return sanitizeClip(JSON.parse(decodeURIComponent(match[1])));
  } catch {
    return null;
  }
}

function clipRaws(clip: SheetClip, target: { row: number; col: number }): Array<Array<ClipCell>> {
  const dRow = clip.cut ? 0 : target.row - clip.origin.row;
  const dCol = clip.cut ? 0 : target.col - clip.origin.col;
  // every cell of the block moves by the same offset
  return clip.cells.map((row) =>
    row.map((cell) => ({ ...cell, raw: cell.raw.startsWith('=') ? shiftFormulaRefs(cell.raw, dRow, dCol) : cell.raw })),
  );
}

/**
 * Cells to write for a paste at `target`: the HOP payload when present (formulas shifted, styles kept),
 * otherwise the TSV text as user input. Cells beyond the grid bounds are dropped and reported.
 */
export function planPaste(
  source: { clip: SheetClip | null; text: string },
  target: { row: number; col: number },
  bounds: { rows: number; cols: number },
): PastePlan {
  const grid: ClipCell[][] = source.clip
    ? clipRaws(source.clip, target)
    : parseTsvClipboard(source.text).map((line) => line.map((raw) => ({ raw })));
  const cells: PasteCell[] = [];
  let clamped = false;
  let rows = 0;
  let cols = 0;
  grid.forEach((line, dr) =>
    line.forEach((cell, dc) => {
      const row = target.row + dr;
      const col = target.col + dc;
      if (row >= bounds.rows || col >= bounds.cols) {
        clamped = true;
        return;
      }
      rows = Math.max(rows, dr + 1);
      cols = Math.max(cols, dc + 1);
      cells.push({ row, col, raw: cell.raw, ...(cell.style ? { style: cell.style } : {}) });
    }),
  );
  return { cells, rows, cols, clamped };
}
