import type { CommandDef, CommandServices, EditorContext } from '@/upstream/commands';
import { t } from '../../hop-i18n';
import { caretPageIndex, runPageAction, type PageAction } from './page-actions';

/** Event the panel listens to; the command stays decoupled from the panel instance. */
export const PAGE_PANEL_TOGGLE_EVENT = 'hop-page-panel-toggle';

export function canEditPages(ctx: EditorContext): boolean {
  return ctx.hasDocument && ctx.isEditable && !ctx.isFormMode;
}

/** Page given by a panel button (`params.pageIndex`) or the page holding the caret. */
function targetPage(services: CommandServices, params?: Record<string, unknown>): number | null {
  const explicit = Number(params?.pageIndex);
  if (params?.pageIndex !== undefined && Number.isInteger(explicit)) return explicit;
  return caretPageIndex(services);
}

function pageCommand(
  id: string,
  label: string,
  toAction: (page: number) => PageAction,
): CommandDef {
  return {
    id,
    label,
    canExecute: canEditPages,
    execute(services, params) {
      const page = targetPage(services, params);
      if (page === null) return;
      runPageAction(services, toAction(page));
    },
  };
}

function moveCommand(id: string, label: string, delta: -1 | 1): CommandDef {
  return {
    id,
    label,
    canExecute: canEditPages,
    execute(services, params) {
      const from = targetPage(services, params);
      if (from === null) return;
      const to = from + delta;
      if (to < 0 || to >= services.wasm.pageCount) return;
      runPageAction(services, { kind: 'move', from, to });
    },
  };
}

export const pagePanelCommands: CommandDef[] = [
  pageCommand('page:add-after', t('hop.page.addAfter'), (page) => ({ kind: 'add-after', page })),
  pageCommand('page:duplicate', t('hop.page.duplicate'), (page) => ({ kind: 'duplicate', page })),
  pageCommand('page:delete', t('hop.page.delete'), (page) => ({ kind: 'delete', page })),
  moveCommand('page:move-up', t('hop.page.moveUp'), -1),
  moveCommand('page:move-down', t('hop.page.moveDown'), 1),
];

export const pagePanelToggleCommand: CommandDef = {
  id: 'view:page-panel',
  label: t('hop.menu.pagePanel'),
  execute(services) {
    services.eventBus.emit(PAGE_PANEL_TOGGLE_EVENT);
  },
};
