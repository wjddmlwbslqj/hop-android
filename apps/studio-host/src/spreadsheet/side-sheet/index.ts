/** Public entry of the shared side sheet. See `types.ts` for the contract. */
export { createSideSheetController } from './controller';
export { renderSideSheetChartPng, type ChartPngOptions, type ChartPngResult } from './chart-png';
export { DEFAULT_TABLE_PALETTE, tableSnapshotToSheetTable } from './table-workbook';
export type { ChartIssue, ChartIssueCode } from './chart-data';
export { SIDE_SHEET_COMPACT_MAX_WIDTH } from './types';
export type {
  ChartModeOptions,
  ChartOrientation,
  SideSheetCloseReason,
  SideSheetController,
  SideSheetControllerOptions,
  SideSheetData,
  SideSheetFeatures,
  SideSheetLabels,
  SideSheetMode,
  SideSheetResult,
  TableModeOptions,
  TablePalette,
} from './types';
