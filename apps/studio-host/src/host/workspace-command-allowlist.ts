/**
 * Workspace command ids that are intentionally NOT registry CommandDefs (cq-22 / cq-23).
 * They are reached only through the workspace's own surfaces (ribbon, context menu, workspace key handler and the
 * mode-scoped Tell Me provider) and travel on SHEET_COMMAND_EVENT / SLIDE_COMMAND_EVENT. Registering them would put
 * workspace-only verbs into the document command palette and the registry mirror for no user benefit.
 * Every entry carries its reason; command-registry-completeness.test.ts fails on unknown, stale or unexplained ids.
 */
function withReason(ids: readonly string[], reason: string): Record<string, string> {
  return Object.fromEntries(ids.map((id) => [id, reason]));
}

const SAVE = 'Ctrl+S / Ctrl+Shift+S inside the workspace (decideWorkspaceFileShortcut), ribbon Save and Tell Me';
const EXPORT = 'workspace ribbon export / Tell Me only; a document-palette entry would export the hidden workspace';
const UNDO = 'Ctrl+Z / Ctrl+Y belong to the workspace key handler; the document edit:undo must not touch the workspace';
const EDIT = 'acts on the workspace selection (ribbon, context menu, Tell Me); meaningless in the document palette';
const READING = 'reading-mode toggle: the global view:dark-pages / view:focus-mode commands route here via the tools router';
const VIEW = 'workspace-only view toggle on the ribbon and Tell Me; no document meaning';
const SHOW = 'F5 / Shift+F5 in the slide key handler, ribbon and Tell Me; documents have view:slideshow';
const PRINT = 'Ctrl+P inside the slide workspace is handled by the slide print handler; ribbon and Tell Me reach it too';

export const EVENT_BUS_ONLY_SHEET_COMMANDS: Readonly<Record<string, string>> = {
  ...withReason(['sheet:save-xlsx'], SAVE),
  ...withReason(['sheet:save-csv', 'sheet:convert-format'], EXPORT),
  ...withReason(['sheet:undo', 'sheet:redo'], UNDO),
  ...withReason([
    'sheet:sort-asc', 'sheet:sort-desc', 'sheet:filter', 'sheet:freeze-top', 'sheet:freeze-col',
    'sheet:freeze-selection', 'sheet:unfreeze', 'sheet:chart-column', 'sheet:chart-bar', 'sheet:chart-line',
    'sheet:chart-area', 'sheet:chart-pie', 'sheet:chart-doughnut', 'sheet:autosum', 'sheet:add-sheet', 'sheet:merge',
    'sheet:insert-row', 'sheet:delete-row', 'sheet:insert-col', 'sheet:delete-col',
  ], EDIT),
  ...withReason(['sheet:cards-view', 'sheet:gridlines', 'sheet:show-formulas'], VIEW),
  ...withReason(['sheet:dark-mode', 'sheet:focus-mode'], READING),
};

export const EVENT_BUS_ONLY_SLIDE_COMMANDS: Readonly<Record<string, string>> = {
  ...withReason(['slide:export-pptx', 'slide:convert-format'], SAVE),
  ...withReason(['slide:export-png'], EXPORT),
  ...withReason(['slide:print'], PRINT),
  ...withReason(['slide:undo', 'slide:redo'], UNDO),
  ...withReason([
    'slide:new', 'slide:duplicate', 'slide:delete', 'slide:next', 'slide:previous', 'slide:edit-object',
    'slide:delete-object', 'slide:duplicate-object', 'slide:copy-object', 'slide:paste-object', 'slide:bring-to-front',
    'slide:send-to-back', 'slide:insert-text-box', 'slide:insert-table', 'slide:insert-chart', 'slide:bold',
    'slide:italic', 'slide:underline', 'slide:strikethrough', 'slide:font-up', 'slide:font-down', 'slide:font-family',
    'slide:font-size', 'slide:format-painter', 'slide:bullet',
  ], EDIT),
  ...withReason(['slide:sorter', 'slide:grid', 'slide:inspector'], VIEW),
  ...withReason(['slide:start-show', 'slide:start-current'], SHOW),
  ...withReason(['slide:dark-mode', 'slide:focus-mode'], READING),
};
