import { formatQualifiedRef, parseQualifiedRef, quoteSheetName } from './chart-refs';
import { rewriteFormulaRefs } from './formula-refs';
import type { Workbook } from './workbook-model';

/** Excel limits a worksheet name to 31 characters and forbids `[ ] : * ? / \`. */
export const MAX_SHEET_NAME_LENGTH = 31;
const FORBIDDEN_CHARS = /[[\]:*?/\\]/;

export type SheetNameError = 'empty' | 'tooLong' | 'invalidChars' | 'edgeQuote' | 'duplicate';

function sameName(a: string, b: string): boolean {
  return a.trim().toLowerCase() === b.trim().toLowerCase();
}

/**
 * Why `name` cannot be the name of the sheet at `ignoreIndex` (the sheet being renamed, or -1 for a
 * new one); null when it is fine. Duplicates are case-insensitive, like in the file formats.
 */
export function validateSheetName(workbook: Workbook, name: string, ignoreIndex = -1): SheetNameError | null {
  const trimmed = name.trim();
  if (trimmed === '') return 'empty';
  if (trimmed.length > MAX_SHEET_NAME_LENGTH) return 'tooLong';
  if (FORBIDDEN_CHARS.test(trimmed)) return 'invalidChars';
  if (trimmed.startsWith("'") || trimmed.endsWith("'")) return 'edgeQuote';
  const clash = workbook.sheets.some((sheet, index) => index !== ignoreIndex && sameName(sheet.name, trimmed));
  return clash ? 'duplicate' : null;
}

/** Points every `OldName!A1` of a formula at `newName` (unqualified references stay as they are). */
export function renameSheetInFormula(formula: string, oldName: string, newName: string): string {
  if (!formula.startsWith('=')) return formula;
  return rewriteFormulaRefs(formula, (ref) => {
    if (ref.sheet === null || !sameName(ref.sheet, oldName)) return null;
    return `${quoteSheetName(newName)}!${formula.slice(ref.shapeStart, ref.end)}`;
  });
}

function renameInChartRef(text: string | undefined, oldName: string, newName: string): string | undefined {
  if (!text) return text;
  const ref = parseQualifiedRef(text);
  return ref && sameName(ref.sheetName, oldName) ? formatQualifiedRef(newName, ref.range) : text;
}

function renameInCharts(workbook: Workbook, oldName: string, newName: string): void {
  for (const sheet of workbook.sheets) {
    for (const chart of sheet.charts) {
      for (const series of chart.series ?? []) {
        for (const key of ['nameRef', 'catRef', 'valRef'] as const) {
          const next = renameInChartRef(series[key], oldName, newName);
          if (next !== undefined && next !== series[key]) series[key] = next;
        }
      }
    }
  }
}

export type RenameSheetResult = { ok: true; name: string } | { ok: false; error: SheetNameError };

/**
 * Renames `workbook.sheets[index]` and rewrites every formula and chart series that referred to it
 * by name, on all sheets. Nothing is changed when the name is not acceptable.
 */
export function renameSheet(workbook: Workbook, index: number, requested: string): RenameSheetResult {
  const sheet = workbook.sheets[index];
  if (!sheet) return { ok: false, error: 'empty' };
  const error = validateSheetName(workbook, requested, index);
  if (error) return { ok: false, error };
  const name = requested.trim();
  const oldName = sheet.name;
  if (oldName !== name) {
    for (const other of workbook.sheets) {
      for (const [key, cell] of Object.entries(other.cells)) {
        if (!cell.raw.startsWith('=')) continue;
        const raw = renameSheetInFormula(cell.raw, oldName, name);
        if (raw !== cell.raw) other.cells[key] = { ...cell, raw };
      }
    }
    renameInCharts(workbook, oldName, name);
    sheet.name = name;
  }
  return { ok: true, name };
}
