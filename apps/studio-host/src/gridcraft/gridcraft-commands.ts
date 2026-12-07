import type { CommandDef } from '@/upstream/commands';
import { t } from '../hop-i18n';

export const OPEN_GRIDCRAFT_EVENT = 'hop-open-gridcraft';

export const viewGridcraftCommand: CommandDef = {
  id: 'view:gridcraft',
  label: t('hop.appSwitcher.gridcraft'),
  shortcutLabel: 'Alt+Shift+G',
  execute(services) {
    services.eventBus.emit(OPEN_GRIDCRAFT_EVENT, { mode: 'toggle' });
  },
};

export const newSpreadsheetCommand: CommandDef = {
  id: 'file:new-spreadsheet',
  label: t('hop.menu.newSpreadsheet'),
  execute(services) {
    services.eventBus.emit(OPEN_GRIDCRAFT_EVENT, { mode: 'blank' });
  },
};
