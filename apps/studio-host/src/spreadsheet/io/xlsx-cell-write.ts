import { escapeXml } from '../../core/docx/xml';
import { isCellError, type CellData, type CellValue } from '../engine/workbook-model';
import { isStorableFormula } from './xlsx-formula-check';
import { toFileFormula } from './xlsx-formula-text';
import type { XlsxWriteReport } from './xlsx-write-report';

/** Maximum number of characters in one cell (also the limit of a cached formula string). */
export const MAX_CELL_TEXT = 32767;

/** ST_CellType `e` only allows these literals; HOP's `#CIRC!` (and anything unknown) is not one of them. */
const OOXML_ERRORS = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A']);

export interface CellWriteContext {
  internString(text: string): number;
  report: XlsxWriteReport;
}

/** Cuts text to the cell limit without splitting a surrogate pair. */
export function clampCellText(text: string, report: XlsxWriteReport): string {
  if (text.length <= MAX_CELL_TEXT) return text;
  report.truncatedTexts += 1;
  const code = text.charCodeAt(MAX_CELL_TEXT - 1);
  const cut = code >= 0xd800 && code <= 0xdbff ? MAX_CELL_TEXT - 1 : MAX_CELL_TEXT;
  return text.slice(0, cut);
}

/** The error literal to store for an in-memory error code. */
export function toOoxmlError(code: string, report?: XlsxWriteReport): string {
  if (OOXML_ERRORS.has(code)) return code;
  if (code === '#CIRC!' && report) report.circularReferences += 1;
  return '#VALUE!';
}

/** True when the formula points into package parts HOP does not write: external workbooks `[1]Sheet!A1`, tables `T[Col]`. */
export function needsMissingParts(body: string): boolean {
  return body.replace(/"(?:[^"]|"")*"/g, '""').includes('[');
}

function textCell(ref: string, sAttr: string, text: string, ctx: CellWriteContext): string {
  return `<c r="${ref}"${sAttr} t="s"><v>${ctx.internString(clampCellText(text, ctx.report))}</v></c>`;
}

/** Cell carrying a plain value (no `<f>`): `value` decides the type, empty values give an empty styled cell. */
function valueCell(ref: string, sAttr: string, value: CellValue, ctx: CellWriteContext, fallbackText: string): string {
  if (typeof value === 'boolean') return `<c r="${ref}"${sAttr} t="b"><v>${value ? 1 : 0}</v></c>`;
  if (typeof value === 'number' && Number.isFinite(value)) return `<c r="${ref}"${sAttr}><v>${value}</v></c>`;
  if (isCellError(value)) return `<c r="${ref}"${sAttr} t="e"><v>${escapeXml(toOoxmlError(value.error, ctx.report))}</v></c>`;
  if (typeof value === 'string') return textCell(ref, sAttr, value, ctx);
  return fallbackText === '' ? `<c r="${ref}"${sAttr}/>` : textCell(ref, sAttr, fallbackText, ctx);
}

/** The cached result of a formula (`t` attribute + `<v>`); empty when there is none to store. */
function cachedResult(value: CellValue, ctx: CellWriteContext): { t: string; v: string } {
  if (typeof value === 'number' && Number.isFinite(value)) return { t: '', v: `<v>${value}</v>` };
  if (typeof value === 'boolean') return { t: ' t="b"', v: `<v>${value ? 1 : 0}</v>` };
  if (typeof value === 'string') return { t: ' t="str"', v: `<v>${escapeXml(clampCellText(value, ctx.report))}</v>` };
  if (isCellError(value)) return { t: ' t="e"', v: `<v>${escapeXml(toOoxmlError(value.error, ctx.report))}</v>` };
  return { t: '', v: '' };
}

function formulaCell(ref: string, sAttr: string, cell: CellData, ctx: CellWriteContext): string {
  const body = toFileFormula(cell.raw);
  if (!isStorableFormula(body)) {
    // Excel would call the whole sheet damaged: keep what the user typed as text instead.
    ctx.report.invalidFormulas += 1;
    return textCell(ref, sAttr, cell.raw, ctx);
  }
  if (needsMissingParts(body)) {
    ctx.report.valueOnlyFormulas += 1;
    return valueCell(ref, sAttr, cell.value, ctx, '');
  }
  const cached = cachedResult(cell.value, ctx);
  return `<c r="${ref}"${sAttr}${cached.t}><f>${escapeXml(body)}</f>${cached.v}</c>`;
}

/** `<c>` element of one cell. `ref` is the A1 reference, `sAttr` the optional ` s="n"` style attribute. */
export function buildCellXml(ref: string, sAttr: string, cell: CellData, ctx: CellWriteContext): string {
  if (cell.raw.startsWith('=')) return formulaCell(ref, sAttr, cell, ctx);
  const strVal = typeof cell.value === 'string' ? cell.value : cell.raw;
  if (cell.raw === '' && cell.value === null) return `<c r="${ref}"${sAttr}/>`;
  return valueCell(ref, sAttr, cell.value, ctx, strVal);
}
