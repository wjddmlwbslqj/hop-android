import { tableCommands as upstreamTableCommands } from '@/upstream/commands';
import type { CommandDef } from '@/upstream/commands';
import { replaceUpstreamCommands } from '../replace-upstream-commands';

export const OPEN_TABLE_SHEET_EVENT = 'hop-open-table-sheet';

const upstreamCreateTable = upstreamTableCommands.find((cmd) => cmd.id === 'table:create');
if (!upstreamCreateTable) {
  throw new Error('Upstream table:create command is missing');
}

const hopTableCommands: CommandDef[] = [
  {
    ...upstreamCreateTable,
    canExecute: (ctx) => ctx.hasDocument,
    execute(services) {
      const ih = services.getInputHandler() as { getCursorPosition?: () => { isTextBox?: boolean } } | null;
      if (ih?.getCursorPosition?.()?.isTextBox) return;
      services.eventBus.emit(OPEN_TABLE_SHEET_EVENT);
    },
  },
];

export const tableCommands = replaceUpstreamCommands(upstreamTableCommands, hopTableCommands);
