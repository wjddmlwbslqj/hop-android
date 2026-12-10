/**
 * Ids of the commands `SheetHostController.runCommand` understands, and the event the registry
 * command defs (`sheet-send-commands.ts`, later Tell Me entries) use to reach the sheet host
 * without importing it. Pure constants: safe for node tests and for the command registry.
 */
export const SHEET_COMMAND_EVENT = 'hop-sheet-command';

export const SHEET_COMMAND_IDS = [
  'sheet:find',
  'sheet:replace',
  'sheet:send-table-to-slide',
  'sheet:send-chart-to-slide',
  'sheet:send-chart-to-doc',
  'sheet:send-table-to-doc',
  'sheet:save-xlsx',
  'sheet:save-csv',
  'sheet:convert-format',
  'sheet:undo',
  'sheet:redo',
  'sheet:sort-asc',
  'sheet:sort-desc',
  'sheet:filter',
  'sheet:freeze-top',
  'sheet:freeze-col',
  'sheet:freeze-selection',
  'sheet:unfreeze',
  'sheet:chart-column',
  'sheet:chart-bar',
  'sheet:chart-line',
  'sheet:chart-area',
  'sheet:chart-pie',
  'sheet:chart-doughnut',
  'sheet:autosum',
  'sheet:cards-view',
  'sheet:gridlines',
  'sheet:show-formulas',
  'sheet:add-sheet',
  'sheet:merge',
  'sheet:insert-row',
  'sheet:delete-row',
  'sheet:insert-col',
  'sheet:delete-col',
  'sheet:print',
  'sheet:print-selection',
  'sheet:dark-mode',
  'sheet:focus-mode',
  'sheet:stats',
  'sheet:read-aloud',
  'sheet:stop-read-aloud',
] as const;

export type SheetCommandId = (typeof SHEET_COMMAND_IDS)[number];

const KNOWN = new Set<string>(SHEET_COMMAND_IDS);

export function isSheetCommandId(id: string): id is SheetCommandId {
  return KNOWN.has(id);
}

export interface SheetCommandEventDetail {
  id: SheetCommandId;
}
