import type { RangeCoord } from './cell-ref';
import { expandToRegion, isSingleCell, trimTitleRows } from './ranges';
import type { Worksheet } from './workbook-model';

/**
 * The range sort / filter / chart commands operate on: a multi-cell selection is used as selected;
 * a single cell grows to the table around it (Excel "current region") and drops title rows above the
 * header, so a title line never becomes the header row.
 */
export function resolveDataRegion(sheet: Worksheet, selection: RangeCoord): RangeCoord {
  if (!isSingleCell(selection, sheet.merges)) return selection;
  return trimTitleRows(sheet, expandToRegion(sheet, selection)).range;
}
