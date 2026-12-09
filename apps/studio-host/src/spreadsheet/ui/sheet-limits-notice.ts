import { gridOverflow, overflowSignature, type GridOverflow } from '../engine/grid-overflow';
import { GRID_MAX_COLS, GRID_MAX_ROWS } from '../engine/size-caps';
import type { RangeCoord } from '../engine/cell-ref';

export type NoticeTranslate = (key: string, params?: Record<string, string | number>) => string;

/** The text of the "cells past the grid are not shown" notice (pure; the translator is injected). */
export function gridOverflowMessage(overflow: GridOverflow, translate: NoticeTranslate, locale = 'en'): string {
  const format = (value: number) => value.toLocaleString(locale);
  const common = { limit: format(GRID_MAX_ROWS), colLimit: format(GRID_MAX_COLS), rows: format(overflow.rows), cols: format(overflow.cols) };
  if (overflow.rows > 0 && overflow.cols > 0) return translate('hop.sheetLimits.gridBoth', common);
  return translate(overflow.rows > 0 ? 'hop.sheetLimits.gridRows' : 'hop.sheetLimits.gridCols', {
    ...common,
    limit: format(overflow.rows > 0 ? GRID_MAX_ROWS : GRID_MAX_COLS),
  });
}

export interface LimitsNotice {
  /** '' when the sheet fits the grid. */
  text: string;
  /** Changes only when the amount of hidden content changes (announce once, not on every repaint). */
  signature: string;
}

export function limitsNoticeFor(used: RangeCoord | null, translate: NoticeTranslate, locale = 'en'): LimitsNotice {
  const overflow = gridOverflow(used);
  return { text: overflow ? gridOverflowMessage(overflow, translate, locale) : '', signature: overflowSignature(overflow) };
}
