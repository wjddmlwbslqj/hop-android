/**
 * Barrel for the pure, DOM-free sheet integration helpers: table snapshots for slides/documents,
 * range detection, find/replace planning, print HTML, statistics and read-aloud text.
 */
export type {
  SheetTransferTable,
  TableSnapshot,
  TransferCell,
  TransferSelection,
  TransferTruncation,
} from './types';
export { normalizeCssColor } from './colors';
export {
  TRANSFER_MAX_COLS,
  TRANSFER_MAX_ROWS,
  getSheetTableForTransfer,
  snapshotRangeForTransfer,
  snapshotToStringRows,
  type SnapshotOptions,
  type TableTransferOptions,
} from './table-transfer';

export {
  detectCurrentRegion,
  detectCurrentRegionAt,
  detectCurrentRegionDetailed,
  expandToRegion,
  expandToRegionDetailed,
  getUsedRange,
  isCellNonEmpty,
  isSingleCell,
  limitRange,
  rangesIntersect,
  sameRange,
  sheetAccessor,
  toAccessor,
  trimTitleRows,
  unionRange,
  visibleColsInRange,
  visibleRowsInRange,
  type GridAccessor,
  type RegionKind,
  type RegionOptions,
  type RegionResult,
  type SheetLike,
  type TrimmedTable,
} from '../engine/ranges';

export {
  createTextMatcher,
  findMatches,
  nextMatchIndex,
  replaceAll,
  replaceInText,
  replaceOne,
  type CellEdit,
  type CellPosition,
  type FindMatch,
  type FindOptions,
  type FindResult,
  type ReplacePlan,
  type SkipReason,
  type SkippedMatch,
  type TextMatcher,
} from '../engine/find-replace';

export {
  buildSheetPrintDocument,
  buildSheetPrintHtml,
  chooseLayout,
  escapeHtml,
  estimateRowHeightMm,
  estimateTextLines,
  pageGeometry,
  paginateRows,
  planSheetPrint,
  type LayoutChoice,
  type Orientation,
  type PaperSize,
  type PrintPage,
  type SheetPrintDocument,
  type SheetPrintOptions,
  type SheetPrintPlan,
} from '../print/print-model';

export {
  computeSelectionStats,
  computeWorkbookStats,
  type SelectionAggregate,
  type SheetStatsEntry,
  type WorkbookStats,
} from '../stats/workbook-stats';

export {
  buildSheetSpeechUnits,
  buildSpeechUnits,
  cleanSpeechText,
  splitSpeechText,
  type SheetSpeechLabels,
  type SheetSpeechOptions,
  type SpeechUnit,
} from '../speech/sheet-speech';
export {
  buildSelectionSpeech,
  type SelectionSpeech,
  type SelectionSpeechOptions,
} from '../speech/sheet-speech-selection';
