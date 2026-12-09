import { t } from '../../hop-i18n';
import { collectSheetSpeechUnits, type SheetSpeechScope, type SheetSpeechSelection, type SheetSpeechUnitInfo } from '../speech/sheet-speech-source';
import { statsCacheFor } from '../stats/stats-cache';
import { selectionInfo, type SheetHostContext } from './sheet-host-context';
import type { SheetHostController } from './sheet-host-types';
import { createPrintAction } from './sheet-print';

/** The sheet's reading / statistics / print entry points that the shared popups and commands call. */
export type ToolActions = Pick<SheetHostController, 'getSpeechUnits' | 'getStats' | 'print'>;

/** The speech units of `scope` for a given selection (the insights part keeps the selection a reading started on). */
export function collectSpeechUnitsFor(
  ctx: SheetHostContext,
  scope: SheetSpeechScope,
  selection: SheetSpeechSelection,
): SheetSpeechUnitInfo[] {
  return collectSheetSpeechUnits({
    workbook: ctx.state.workbook,
    selection,
    scope,
    labels: {
      rowLabel: (row) => t('hop.sheetView.speechRow', { row }),
      headerLabel: t('hop.sheetView.speechHeader'),
      errorLabel: t('hop.sheetView.speechError'),
    },
  });
}

export function createToolActions(ctx: SheetHostContext): ToolActions {
  return {
    getSpeechUnits(opts) {
      const selection = selectionInfo(ctx);
      return collectSpeechUnitsFor(ctx, opts?.scope ?? 'selection', { sheetIndex: selection.sheetIndex, range: selection.range });
    },
    getStats() {
      const selection = selectionInfo(ctx);
      const { workbook, version } = ctx.state;
      // Revision-keyed: the popup follows the cursor without rescanning the sheet (sh-01).
      const stats = statsCacheFor(ctx.state);
      return {
        sheetIndex: selection.sheetIndex,
        sheetName: workbook.sheets[selection.sheetIndex]?.name ?? '',
        workbook: stats.workbook(workbook, version),
        selection: stats.selection(workbook, selection.range, selection.sheetIndex, version),
      };
    },
    print: createPrintAction(ctx),
  };
}
