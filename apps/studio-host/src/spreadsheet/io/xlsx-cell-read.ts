import { firstChild, textContent, type XmlElement } from '../../core/docx/xml';
import { parseCellRef, shiftFormulaRefs } from '../engine/cell-ref';
import { parseUserInput } from '../engine/number-format';
import type { CellData, CellErrorCode, CellValue, CellStyle } from '../engine/workbook-model';
import { fromFileFormula } from './xlsx-formula-text';

const ERROR_CODES = new Set<string>(['#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#N/A', '#NUM!', '#NULL!']);

interface SharedFormulaMaster {
  raw: string;
  row: number;
  col: number;
}

export interface CellReadContext {
  sharedStrings: readonly string[];
  cellStyles: readonly CellStyle[];
  /** Master formula of every shared-formula group of the sheet being read (`si` -> master). */
  sharedFormulas: Map<string, SharedFormulaMaster>;
}

export interface ReadCell {
  row: number;
  col: number;
  cell: CellData;
}

/**
 * Text that starts with `=` is TEXT in a file (a formula would be an `<f>`); HOP's `'` prefix keeps it text
 * instead of turning it into a formula the moment the cell is evaluated.
 */
function textRaw(text: string): string {
  return text.startsWith('=') ? `'${text}` : text;
}

function cachedValue(cEl: XmlElement, type: string): CellValue {
  const text = textContent(firstChild(cEl, 'v'));
  if (text === '') return null;
  if (type === 'b') return text === '1';
  if (type === 'str') return text;
  if (type === 'e') return ERROR_CODES.has(text) ? { error: text as CellErrorCode } : null;
  const num = Number(text);
  return Number.isNaN(num) ? null : num;
}

/** `=...` text of a formula cell; shared formulas (`t="shared"`) are expanded from their master cell. */
function formulaRaw(fEl: XmlElement, row: number, col: number, ctx: CellReadContext): string | null {
  const body = textContent(fEl);
  const shared = fEl.attrs.t === 'shared' ? fEl.attrs.si : undefined;
  if (shared === undefined) return body === '' ? null : fromFileFormula(body);
  if (body !== '') {
    const raw = fromFileFormula(body);
    ctx.sharedFormulas.set(shared, { raw, row, col });
    return raw;
  }
  const master = ctx.sharedFormulas.get(shared);
  return master ? shiftFormulaRefs(master.raw, row - master.row, col - master.col) : null;
}

function plainCell(cEl: XmlElement, type: string, ctx: CellReadContext): { raw: string; value: CellValue } {
  const vEl = firstChild(cEl, 'v');
  if (type === 's') {
    const text = ctx.sharedStrings[Number(textContent(vEl))] ?? '';
    return { raw: textRaw(text), value: text };
  }
  if (type === 'inlineStr') {
    const isEl = firstChild(cEl, 'is');
    const text = textContent(firstChild(isEl, 't')) || textContent(isEl);
    return { raw: textRaw(text), value: text };
  }
  if (type === 'b') {
    const on = textContent(vEl) === '1';
    return { raw: on ? 'TRUE' : 'FALSE', value: on };
  }
  if (type === 'str') {
    const text = textContent(vEl);
    return { raw: textRaw(text), value: text };
  }
  if (type === 'e') {
    const code = textContent(vEl);
    return ERROR_CODES.has(code) ? { raw: code, value: { error: code as CellErrorCode } } : { raw: code, value: code };
  }
  if (!vEl) return { raw: '', value: null };
  const raw = textContent(vEl);
  return { raw, value: parseUserInput(raw).value };
}

/** One `<c>` element. Returns null for cells without a valid reference or without content and style. */
export function readCell(cEl: XmlElement, ctx: CellReadContext): ReadCell | null {
  const coord = cEl.attrs.r ? parseCellRef(cEl.attrs.r) : null;
  if (!coord) return null;
  const type = cEl.attrs.t ?? '';
  const styleIndex = Number(cEl.attrs.s);
  const base = Number.isFinite(styleIndex) ? ctx.cellStyles[styleIndex] : undefined;
  const style = base ? { ...base } : undefined;

  const fEl = firstChild(cEl, 'f');
  const formula = fEl ? formulaRaw(fEl, coord.row, coord.col, ctx) : null;
  const { raw, value } = formula !== null ? { raw: formula, value: cachedValue(cEl, type) } : plainCell(cEl, type, ctx);

  if (raw === '' && !style) return null;
  return { row: coord.row, col: coord.col, cell: { raw, value, ...(style && Object.keys(style).length > 0 ? { style } : {}) } };
}
