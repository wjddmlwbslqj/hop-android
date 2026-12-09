/**
 * The Tell Me providers of the sheet and slide workspaces: the action tables (`sheet-tell-me-actions.ts`,
 * `slide-tell-me-actions.ts`) joined with a lazy view of the host (probe for preconditions) and the event bus
 * (execution). Hosts are created after `mountTellMe`, so every host access goes through a getter.
 */
import { SLIDE_COMMAND_EVENT, isSlideCommandId, type SlideCommandEventDetail } from '../../presentation/slide-command-ids';
import { buildSlideActionDefs } from '../../presentation/slide-tell-me-actions';
import { createSlideProbe, type SlideProbeHost } from '../../presentation/slide-tell-me-probe';
import { SHEET_COMMAND_EVENT, isSheetCommandId, type SheetCommandEventDetail } from '../../spreadsheet/sheet-command-ids';
import { buildSheetActionDefs } from '../../spreadsheet/sheet-tell-me-actions';
import { createSheetProbe, type SheetProbeHost } from '../../spreadsheet/sheet-tell-me-probe';
import type { ModeActionProvider } from './tell-me-modes';

export interface TellMeProviderDeps {
  getSheetHost: () => SheetProbeHost | null | undefined;
  getSlideHost: () => SlideProbeHost | null | undefined;
  /** event bus emit: the same channel the registry commands use, forwarded to the hosts by main.ts */
  emit: (event: string, payload: unknown) => void;
}

export function createModeProviders(deps: TellMeProviderDeps): ModeActionProvider[] {
  const sheetDefs = buildSheetActionDefs();
  const slideDefs = buildSlideActionDefs();
  return [
    {
      mode: 'spreadsheet',
      listActions: () => sheetDefs,
      createProbe: () => createSheetProbe(deps.getSheetHost()),
      run(id) {
        if (!isSheetCommandId(id) || !deps.getSheetHost()) return false;
        const detail: SheetCommandEventDetail = { id };
        deps.emit(SHEET_COMMAND_EVENT, detail);
        return true;
      },
    },
    {
      mode: 'presentation',
      listActions: () => slideDefs,
      createProbe: () => createSlideProbe(deps.getSlideHost()),
      run(id) {
        if (!isSlideCommandId(id) || !deps.getSlideHost()) return false;
        const detail: SlideCommandEventDetail = { id };
        deps.emit(SLIDE_COMMAND_EVENT, detail);
        return true;
      },
    },
  ];
}
