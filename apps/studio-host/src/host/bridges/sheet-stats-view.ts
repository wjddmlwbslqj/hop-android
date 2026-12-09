/**
 * View model of the sheet statistics popup (pure; the translator is injected). It is `buildSheetStatsPanel`
 * (which numbers appear, in which group) split into the two blocks the popup draws, plus the per-sheet table.
 * Every number comes from `SheetHostController.getStats()`; nothing is recomputed here.
 */
import type { SheetStats } from '../../spreadsheet/ui/sheet-host-types';
import { buildSheetStatsPanel, formatStatNumber, type SheetStatsRow, type StatsTranslate } from './sheet-stats-rows';

export interface SheetStatsSheetRow {
  name: string;
  used: string;
  formulas: string;
  charts: string;
  /** the sheet the cursor is on */
  active: boolean;
}

export interface SheetStatsView {
  title: string;
  /** "Current sheet: Sales" */
  activeSheet: string;
  workbook: SheetStatsRow[];
  selectionHeading: string;
  selection: SheetStatsRow[];
  /** one row per sheet; empty for a single-sheet workbook (the workbook block already says it all) */
  sheets: SheetStatsSheetRow[];
}

export function buildSheetStatsView(stats: SheetStats, translate: StatsTranslate, locale = 'en'): SheetStatsView {
  const panel = buildSheetStatsPanel(stats, translate, locale);
  const n = (value: number) => formatStatNumber(value, locale);
  const perSheet = stats.workbook.perSheet;
  return {
    title: panel.title,
    activeSheet: translate('hop.sheetInsights.statsActiveSheet', { name: stats.sheetName }),
    workbook: panel.rows.filter((row) => row.group === 'workbook'),
    selectionHeading: panel.selectionHeading,
    selection: panel.rows.filter((row) => row.group === 'selection'),
    sheets:
      perSheet.length > 1
        ? perSheet.map((entry, index) => ({
            name: entry.name,
            used: n(entry.usedCells),
            formulas: n(entry.formulaCells),
            charts: n(entry.charts),
            active: index === stats.sheetIndex,
          }))
        : [],
  };
}
