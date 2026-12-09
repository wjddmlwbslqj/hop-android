/** Per-mode suggestions, i18n key sets and focus targets of the Tell Me palette (pure data, no DOM). */
import type { AppMode } from '../bridges/app-mode';
import { TELL_ME_SUGGESTED_IDS } from './tell-me-model';
import type { WorkspaceMode } from './tell-me-modes';

export const TELL_ME_SUGGESTED_IDS_BY_MODE: Readonly<Record<AppMode, readonly string[]>> = {
  document: TELL_ME_SUGGESTED_IDS,
  spreadsheet: [
    'sheet:sort-asc',
    'sheet:filter',
    'sheet:chart-column',
    'sheet:autosum',
    'sheet:find',
    'sheet:freeze-top',
    'sheet:send-table-to-slide',
    'sheet:send-chart-to-slide',
    'sheet:save-xlsx',
    'sheet:print',
    'sheet:dark-mode',
    'view:presentation',
  ],
  presentation: [
    'slide:new',
    'slide:start-show',
    'slide:find',
    'slide:outline',
    'slide:insert-table',
    'slide:insert-chart',
    'slide:export-markdown',
    'slide:export-png-zip',
    'slide:stats',
    'slide:read-aloud',
    'file:open',
    'view:spreadsheet',
  ],
};

export interface PaletteTextKeys {
  placeholder: string;
  title: string;
  suggested: string;
  noResults: string;
}

/** i18n keys of the mode-dependent texts; the document keeps the original keys. */
export function paletteTextKeys(mode: AppMode): PaletteTextKeys {
  if (mode === 'spreadsheet') {
    return {
      placeholder: 'hop.tellMeModes.placeholderSheet',
      title: 'hop.tellMeModes.titleSheet',
      suggested: 'hop.tellMeModes.suggestedSheet',
      noResults: 'hop.tellMeModes.noResultsSheet',
    };
  }
  if (mode === 'presentation') {
    return {
      placeholder: 'hop.tellMeModes.placeholderSlide',
      title: 'hop.tellMeModes.titleSlide',
      suggested: 'hop.tellMeModes.suggestedSlide',
      noResults: 'hop.tellMeModes.noResultsSlide',
    };
  }
  return { placeholder: 'hop.tellMe.placeholder', title: 'hop.tellMe.title', suggested: 'hop.tellMe.suggested', noResults: 'hop.tellMe.noResults' };
}

/** After Esc the focus goes back to the previous element; when that is gone, to this workspace element (if any). */
export const WORKSPACE_FOCUS_SELECTORS: Readonly<Record<WorkspaceMode, string>> = {
  spreadsheet: '#hop-sheet-workspace .hop-sh-grid-scroll',
  // the stage viewport is the slide workspace's focus target (tabindex -1; the key handlers live on window)
  presentation: '#hop-slide-workspace .hop-sl-canvas-viewport',
};
