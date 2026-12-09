/**
 * Presentation of `SheetHostController.getStats()` for the shared statistics popup: pure, with the
 * translator injected so node tests (and any other surface) can supply their own words.
 * The popup itself is wired elsewhere; this module only decides WHAT rows it shows.
 */
import type { SheetStats } from '../../spreadsheet/ui/sheet-host-types';

export type StatsTranslate = (key: string, params?: Record<string, string | number>) => string;

export interface SheetStatsRow {
  label: string;
  value: string;
  /** 'workbook' rows describe the file, 'selection' rows the current selection. */
  group: 'workbook' | 'selection';
}

export interface SheetStatsPanel {
  title: string;
  /** Sub-heading of the 'selection' rows, e.g. "Selection (A1:C5)". */
  selectionHeading: string;
  rows: SheetStatsRow[];
}

export function formatStatNumber(value: number, locale: string): string {
  if (!Number.isFinite(value)) return String(value);
  return new Intl.NumberFormat(locale, { maximumFractionDigits: 6 }).format(value);
}

/**
 * Rows of the stats popup: sheets, used cells, formula cells, (error cells when there are any),
 * charts; then the selection block. Sum / average / min / max appear only when the selection holds
 * numbers, hidden rows only when a filter hides some.
 */
export function buildSheetStatsPanel(stats: SheetStats, translate: StatsTranslate, locale = 'en'): SheetStatsPanel {
  const n = (value: number) => formatStatNumber(value, locale);
  const { workbook, selection } = stats;
  const rows: SheetStatsRow[] = [
    { group: 'workbook', label: translate('hop.sheetView.statSheets'), value: n(workbook.sheets) },
    { group: 'workbook', label: translate('hop.sheetView.statUsedCells'), value: n(workbook.usedCells) },
    { group: 'workbook', label: translate('hop.sheetView.statFormulaCells'), value: n(workbook.formulaCells) },
  ];
  if (workbook.errorCells > 0) {
    rows.push({ group: 'workbook', label: translate('hop.sheetView.statErrorCells'), value: n(workbook.errorCells) });
  }
  rows.push({ group: 'workbook', label: translate('hop.sheetView.statCharts'), value: n(workbook.charts) });

  rows.push({ group: 'selection', label: translate('hop.sheetView.statSelectionCells'), value: n(selection.count) });
  if (selection.numericCount > 0) {
    const numeric: Array<[string, number | null]> = [
      ['hop.sheetView.statSelectionNumbers', selection.numericCount],
      ['hop.sheetView.statSum', selection.sum],
      ['hop.sheetView.statAverage', selection.avg],
      ['hop.sheetView.statMin', selection.min],
      ['hop.sheetView.statMax', selection.max],
    ];
    for (const [key, value] of numeric) {
      if (value !== null) rows.push({ group: 'selection', label: translate(key), value: n(value) });
    }
  }
  if (selection.hiddenRows > 0) {
    rows.push({ group: 'selection', label: translate('hop.sheetView.statHiddenRows'), value: n(selection.hiddenRows) });
  }
  return {
    title: translate('hop.sheetView.statsTitle'),
    selectionHeading: translate('hop.sheetView.statSelection', { address: selection.address }),
    rows,
  };
}
