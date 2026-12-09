import type { CommandDef } from '@/upstream/commands';
import { getAppMode } from '../host/bridges/app-mode';
import { t } from '../hop-i18n';
import {
  SLIDE_COMMAND_EVENT,
  slideCommandSpec,
  type SlideCommandEventDetail,
  type SlideCommandId,
} from './slide-command-ids';

/**
 * Registry commands of the slide workspace. They only travel through the event bus: `main.ts` forwards the event to
 * `runSlideCommand(presentationHost, id)`, so the command layer never imports the slide host.
 * Labels are read lazily so a language switch is honoured.
 */
export function slideCommandDef(id: SlideCommandId): CommandDef {
  return {
    id,
    get label() {
      return t(slideCommandSpec(id).labelKey);
    },
    canExecute: () => getAppMode() === 'presentation',
    execute(services) {
      const detail: SlideCommandEventDetail = { id };
      services.eventBus.emit(SLIDE_COMMAND_EVENT, detail);
    },
  };
}

export const slideFindCommand = slideCommandDef('slide:find');
export const slideReplaceCommand = slideCommandDef('slide:replace');
export const slideOutlineCommand = slideCommandDef('slide:outline');

/** Contributed to the existing `view` command group (a ninth group would break the group-count guard). */
export const slideWorkspaceCommands: readonly CommandDef[] = [slideFindCommand, slideReplaceCommand, slideOutlineCommand];
