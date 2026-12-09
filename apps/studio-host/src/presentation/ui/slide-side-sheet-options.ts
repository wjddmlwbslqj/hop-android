/** Per-session settings of the shared side sheet when it is mounted in the slide workspace (labels, palette, features). */
import { t } from '../../hop-i18n';
import type { SideSheetFeatures, SideSheetLabels, TablePalette } from '../../spreadsheet/side-sheet';
import type { SlideTheme } from '../model/themes';

/** One pane per slide workspace; ids never clash with the document instance (`hop-ts`, `hop-table-sheet-pane`). */
export const SLIDE_SIDE_SHEET_PANE_ID = 'hop-sl-side-sheet';
export const SLIDE_SIDE_SHEET_ID_PREFIX = 'hop-sl-ts';

/** D1: a slide table keeps visible text + fill / colour / bold / alignment; merges and italics do not persist. */
export const SLIDE_TABLE_FEATURES: SideSheetFeatures = {
  merge: false,
  italic: false,
  numberFormats: true,
  autosum: true,
  resize: true,
  keypad: true,
  cards: true,
  totalRow: true,
  quickBlank: true,
};

/** The sheet previews the slide table: header, stripes and text colours of the deck theme. */
export function slideTablePalette(theme: SlideTheme): TablePalette {
  return {
    headerBg: theme.tableHeaderBg,
    headerText: theme.tableHeaderText,
    totalBg: theme.tableStripeBg,
    bodyBg: theme.surface,
    stripeBg: theme.tableStripeBg,
    bodyText: theme.bodyColor,
  };
}

export function tableLabels(editing: boolean): SideSheetLabels {
  const title = t(editing ? 'hop.slideSheetLink.tableEditTitle' : 'hop.slideSheetLink.tableInsertTitle');
  return {
    title,
    ariaLabel: title,
    applyLabel: t(editing ? 'hop.slideSheetLink.updateApply' : 'hop.slideSheetLink.insertApply'),
    setupSubtitle: t('hop.slideSheetLink.tableSetupSubtitle'),
  };
}

export function chartSessionLabels(editing: boolean): SideSheetLabels {
  const title = t(editing ? 'hop.slideSheetLink.chartEditTitle' : 'hop.slideSheetLink.chartInsertTitle');
  return {
    title,
    ariaLabel: title,
    applyLabel: t(editing ? 'hop.slideSheetLink.updateApply' : 'hop.slideSheetLink.insertApply'),
  };
}
