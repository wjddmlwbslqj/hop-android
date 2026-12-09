import type { ReplacePlan } from './find-replace';
import { parseUserInput } from './number-format';
import { cellKey, getCell, type CellData, type Workbook, type Worksheet } from './workbook-model';

/**
 * The one place that turns typed text into a cell (grid editor, formula bar, cards view, paste and
 * find/replace all use it): empty text clears an unstyled cell, `=...` stays a formula (its value is
 * computed by the next recalculation), everything else is parsed like Excel input. Styles and notes
 * of the previous cell are kept; a number format is inferred (`₩1,000`, `12%`) only when the cell
 * has none yet.
 */
export function setCellFromUserInput(sheet: Worksheet, row: number, col: number, raw: string): void {
  const key = cellKey(row, col);
  const prev = getCell(sheet, row, col);
  if (raw === '' && !prev?.style && !prev?.note) {
    delete sheet.cells[key];
    return;
  }
  if (raw.startsWith('=')) {
    sheet.cells[key] = { ...(prev ?? {}), raw, value: null };
    return;
  }
  const parsed = parseUserInput(raw);
  const nextStyle = parsed.inferredNumFmt && !prev?.style?.numFmt
    ? { ...(prev?.style ?? {}), numFmt: parsed.inferredNumFmt }
    : prev?.style;
  const next: CellData = {
    raw,
    value: parsed.value,
    ...(nextStyle ? { style: nextStyle } : {}),
    ...(prev?.note ? { note: prev.note } : {}),
  };
  sheet.cells[key] = next;
}

/** Applies a find/replace plan through `setCellFromUserInput`. Returns the number of cells written. */
export function applyReplacePlan(workbook: Workbook, plan: ReplacePlan): number {
  let written = 0;
  for (const edit of plan.edits) {
    const sheet = workbook.sheets[edit.sheet];
    if (!sheet) continue;
    setCellFromUserInput(sheet, edit.row, edit.col, edit.after);
    written += 1;
  }
  return written;
}
