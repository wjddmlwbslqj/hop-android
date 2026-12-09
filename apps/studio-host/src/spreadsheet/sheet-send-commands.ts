import type { CommandDef } from '@/upstream/commands';
import { getAppMode } from '../host/bridges/app-mode';
import { t } from '../hop-i18n';
import { SHEET_COMMAND_EVENT, type SheetCommandEventDetail, type SheetCommandId } from './sheet-command-ids';

/**
 * Registry commands for the spreadsheet workspace (find / replace, the "send to slide / document"
 * actions, print / save as PDF, statistics and read aloud). They only travel through the event bus: `main.ts` forwards the event to
 * `sheetHost.runCommand(id)`, so the command layer never imports the sheet host.
 * Labels are read lazily so a language switch is honoured.
 */
function sheetCommand(id: SheetCommandId, labelKey: () => string): CommandDef {
  return {
    id,
    get label() {
      return labelKey();
    },
    canExecute: () => getAppMode() === 'spreadsheet',
    execute(services) {
      const detail: SheetCommandEventDetail = { id };
      services.eventBus.emit(SHEET_COMMAND_EVENT, detail);
    },
  };
}

export const sheetFindCommand = sheetCommand('sheet:find', () => t('command.edit.find.label'));
export const sheetReplaceCommand = sheetCommand('sheet:replace', () => t('hop.findReplaceSheet.replace'));
export const sheetSendTableToSlideCommand = sheetCommand('sheet:send-table-to-slide', () => t('hop.sheetSend.cmdTableToSlide'));
export const sheetSendChartToSlideCommand = sheetCommand('sheet:send-chart-to-slide', () => t('hop.sheetSend.cmdChartToSlide'));
export const sheetSendTableToDocCommand = sheetCommand('sheet:send-table-to-doc', () => t('hop.sheet.insertToDoc'));
export const sheetSendChartToDocCommand = sheetCommand('sheet:send-chart-to-doc', () => t('hop.sheetSend.cmdChartToDoc'));
export const sheetPrintCommand = sheetCommand('sheet:print', () => t('hop.sheetPrint.cmdPrint'));
export const sheetPrintSelectionCommand = sheetCommand('sheet:print-selection', () => t('hop.sheetPrint.cmdPrintSelection'));
export const sheetStatsCommand = sheetCommand('sheet:stats', () => t('hop.sheetInsights.cmdStats'));
export const sheetReadAloudCommand = sheetCommand('sheet:read-aloud', () => t('hop.sheetInsights.cmdRead'));
export const sheetStopReadAloudCommand = sheetCommand('sheet:stop-read-aloud', () => t('hop.sheetInsights.cmdStop'));

/** Contributed to the existing `view` command group (a ninth group would break the group-count guard). */
export const sheetWorkspaceCommands: readonly CommandDef[] = [
  sheetFindCommand,
  sheetReplaceCommand,
  sheetSendTableToSlideCommand,
  sheetSendChartToSlideCommand,
  sheetSendTableToDocCommand,
  sheetSendChartToDocCommand,
  sheetPrintCommand,
  sheetPrintSelectionCommand,
  sheetStatsCommand,
  sheetReadAloudCommand,
  sheetStopReadAloudCommand,
];
