import type { CommandDef } from '@/upstream/commands';
import { t } from '../hop-i18n';

export const OPEN_PRESENTATION_EVENT = 'hop-open-presentation';

export const viewPresentationCommand: CommandDef = {
  id: 'view:presentation',
  label: t('hop.appSwitcher.slides'),
  shortcutLabel: 'Alt+Shift+P',
  execute(services) {
    services.eventBus.emit(OPEN_PRESENTATION_EVENT, { mode: 'toggle' });
  },
};

export const newPresentationCommand: CommandDef = {
  id: 'file:new-presentation',
  label: t('hop.menu.newPresentation'),
  execute(services) {
    services.eventBus.emit(OPEN_PRESENTATION_EVENT, { mode: 'blank' });
  },
};
