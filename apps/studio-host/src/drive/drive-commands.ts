import type { CommandDef } from '@/upstream/commands';
import { t } from '../hop-i18n';

export const DRIVE_OPEN_EVENT = 'hop-drive-open';
export const DRIVE_SAVE_EVENT = 'hop-drive-save';

export const openDriveCommand: CommandDef = {
  id: 'file:open-drive',
  label: t('hop.drive.commandOpen'),
  shortcutLabel: 'Ctrl+Alt+D',
  execute(services) {
    services.eventBus.emit(DRIVE_OPEN_EVENT);
  },
};

export const saveToDriveCommand: CommandDef = {
  id: 'file:save-to-drive',
  label: t('hop.drive.commandSave'),
  execute(services) {
    services.eventBus.emit(DRIVE_SAVE_EVENT);
  },
};
