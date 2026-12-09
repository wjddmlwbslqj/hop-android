import { attr, childElements, findDescendants, firstChild, type XmlElement } from '../../core/docx/xml';
import { parseRangeRef } from '../engine/cell-ref';
import { cellKey, type Worksheet } from '../engine/workbook-model';
import { readCell, type CellReadContext } from './xlsx-cell-read';
import { readConditionalFormats, type Dxf } from './xlsx-cond-format';
import type { FeatureTally } from './xlsx-features';
import { readDataValidations } from './xlsx-validation';

/** Parsing of one `<worksheet>` element into a model worksheet. */

export interface SheetReadContext {
  cells: CellReadContext;
  dxfs: readonly Dxf[];
  tally: FeatureTally;
  /** Prefix of generated conditional-rule ids (`cf-<sheetNumber>`). */
  idPrefix: string;
}

const isOn = (value: string | undefined): boolean => value === '1' || value === 'true';

function readViews(ws: XmlElement, sheet: Worksheet): void {
  const sheetView = firstChild(firstChild(ws, 'sheetViews'), 'sheetView');
  if (sheetView?.attrs.showGridLines === '0') sheet.showGridlines = false;
  const pane = firstChild(sheetView, 'pane');
  if (pane && pane.attrs.state?.startsWith('frozen')) {
    const ySplit = Number(pane.attrs.ySplit ?? 0);
    const xSplit = Number(pane.attrs.xSplit ?? 0);
    if (ySplit > 0 || xSplit > 0) sheet.freeze = { row: Math.round(ySplit), col: Math.round(xSplit) };
  }
}

/** Column widths in px; a hidden column has width 0 (the model's convention for hidden). */
function readCols(ws: XmlElement, sheet: Worksheet): void {
  for (const colEl of childElements(firstChild(ws, 'cols'), 'col')) {
    const min = Number(colEl.attrs.min);
    const max = Number(colEl.attrs.max);
    if (!Number.isFinite(min) || !Number.isFinite(max)) continue;
    const hidden = isOn(colEl.attrs.hidden);
    const wChars = Number(colEl.attrs.width);
    if (!hidden && !(Number.isFinite(wChars) && wChars > 0)) continue;
    const px = hidden ? 0 : Math.max(36, Math.min(420, Math.round(wChars * 8)));
    for (let c = min - 1; c <= max - 1; c += 1) {
      if (c >= 0 && c < 256) sheet.colWidths[c] = px;
    }
  }
}

function readRows(ws: XmlElement, sheet: Worksheet, ctx: SheetReadContext): void {
  for (const rowEl of childElements(firstChild(ws, 'sheetData'), 'row')) {
    const rowNum = Number(rowEl.attrs.r);
    const rIdx = Number.isFinite(rowNum) && rowNum > 0 ? rowNum - 1 : -1;
    const ht = Number(rowEl.attrs.ht);
    if (rIdx >= 0 && isOn(rowEl.attrs.hidden)) sheet.rowHeights[rIdx] = 0;
    else if (rIdx >= 0 && Number.isFinite(ht) && ht > 0) sheet.rowHeights[rIdx] = Math.max(18, Math.round((ht * 96) / 72));

    for (const cEl of childElements(rowEl, 'c')) {
      const read = readCell(cEl, ctx.cells);
      if (read) sheet.cells[cellKey(read.row, read.col)] = read.cell;
    }
  }
}

function readMergesAndFilter(ws: XmlElement, sheet: Worksheet): void {
  for (const mEl of childElements(firstChild(ws, 'mergeCells'), 'mergeCell')) {
    const range = mEl.attrs.ref ? parseRangeRef(mEl.attrs.ref) : null;
    if (range) sheet.merges.push(range);
  }
  const afEl = firstChild(ws, 'autoFilter');
  if (afEl?.attrs.ref) {
    const range = parseRangeRef(afEl.attrs.ref);
    if (range) sheet.filter = { range, columns: {} };
  }
}

/** Features of the worksheet that are not read at all: counted for the open notice. */
function tallyUnsupported(ws: XmlElement, ctx: SheetReadContext): void {
  const { tally } = ctx;
  tally.add('hyperlink', childElements(firstChild(ws, 'hyperlinks'), 'hyperlink').length);
  tally.add('table', childElements(firstChild(ws, 'tableParts'), 'tablePart').length);
  if (isOn(firstChild(ws, 'sheetProtection')?.attrs.sheet)) tally.add('protection');
  const ext = firstChild(ws, 'extLst');
  if (ext) {
    tally.add('sparkline', findDescendants(ext, 'sparklineGroup').length);
    tally.add('dataValidation', findDescendants(ext, 'dataValidation').length);
    tally.add('conditionalFormat', findDescendants(ext, 'cfRule').filter((r) => r.attrs.type !== 'dataBar').length);
  }
}

/** Fills `sheet` from a `<worksheet>` element. Returns the relationship id of its `<drawing>` (charts, pictures). */
export function readWorksheet(ws: XmlElement, sheet: Worksheet, ctx: SheetReadContext): string | undefined {
  readViews(ws, sheet);
  readCols(ws, sheet);
  readRows(ws, sheet, ctx);
  readMergesAndFilter(ws, sheet);

  const cf = readConditionalFormats(ws, ctx.dxfs, ctx.idPrefix);
  sheet.conditionalRules = cf.rules;
  ctx.tally.add('conditionalFormat', cf.unsupported);
  const validations = readDataValidations(ws);
  if (validations.length > 0) sheet.validations = validations;
  tallyUnsupported(ws, ctx);
  return attr(firstChild(ws, 'drawing'), 'r:id');
}
