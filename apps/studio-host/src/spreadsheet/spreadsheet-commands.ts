import type { CommandDef } from '@/upstream/commands';
import { t } from '../hop-i18n';

export const OPEN_SPREADSHEET_EVENT = 'hop-open-spreadsheet';

export const viewSpreadsheetCommand: CommandDef = {
  id: 'view:spreadsheet',
  label: t('hop.appSwitcher.sheet'),
  shortcutLabel: 'Alt+Shift+G',
  execute(services) {
    services.eventBus.emit(OPEN_SPREADSHEET_EVENT, { mode: 'toggle' });
  },
};

export const newSpreadsheetCommand: CommandDef = {
  id: 'file:new-spreadsheet',
  label: t('hop.menu.newSpreadsheet'),
  execute(services) {
    services.eventBus.emit(OPEN_SPREADSHEET_EVENT, { mode: 'blank' });
  },
};
