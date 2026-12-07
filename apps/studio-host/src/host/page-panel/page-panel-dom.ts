/** DOM builders for the page panel: the header and one list item per page. */
import { t } from '../../hop-i18n';

export type PageItemAction = 'move-up' | 'move-down' | 'duplicate' | 'delete';

/** Command run by each per-thumbnail action button. */
export const PAGE_ITEM_COMMANDS: Record<PageItemAction, string> = {
  'move-up': 'page:move-up',
  'move-down': 'page:move-down',
  duplicate: 'page:duplicate',
  delete: 'page:delete',
};

const ACTION_BUTTONS: readonly { action: PageItemAction; glyph: string; label: () => string }[] = [
  { action: 'move-up', glyph: '▲', label: () => t('hop.page.moveUp') },
  { action: 'move-down', glyph: '▼', label: () => t('hop.page.moveDown') },
  { action: 'duplicate', glyph: '⧉', label: () => t('hop.page.duplicate') },
  { action: 'delete', glyph: '✕', label: () => t('hop.page.delete') },
];

export interface PageItemState {
  page: number;
  pageNumber: number;
  width: number;
  height: number;
  section: number;
  canMoveUp: boolean;
  canMoveDown: boolean;
  canDelete: boolean;
}

export interface PageListItem {
  item: HTMLLIElement;
  thumb: HTMLButtonElement;
  canvas: HTMLCanvasElement;
  number: HTMLSpanElement;
  actions: Record<PageItemAction, HTMLButtonElement>;
}

function iconButton(className: string, glyph: string, label: string): HTMLButtonElement {
  const button = document.createElement('button');
  button.type = 'button';
  button.className = className;
  button.textContent = glyph;
  button.title = label;
  button.setAttribute('aria-label', label);
  return button;
}

function actionButton(action: PageItemAction, glyph: string, label: string): HTMLButtonElement {
  const button = iconButton('hop-page-action', glyph, label);
  button.dataset.pageAction = action;
  return button;
}

/** Panel header: title, "add page" and close buttons. */
export function createPanelHeader(onAdd: () => void, onClose: () => void): HTMLElement {
  const header = document.createElement('div');
  header.className = 'hop-page-panel-header';
  const title = document.createElement('span');
  title.className = 'hop-page-panel-title';
  title.textContent = t('hop.pagePanel.title');
  const add = iconButton('hop-page-add', '+', t('hop.page.addAfter'));
  add.addEventListener('click', onAdd);
  const close = iconButton('hop-page-panel-close', '\u2715', t('hop.common.close'));
  close.addEventListener('click', onClose);
  header.append(title, add, close);
  return header;
}

export function createPageListItem(): PageListItem {
  const item = document.createElement('li');
  item.className = 'hop-page-item';
  const thumb = document.createElement('button');
  thumb.type = 'button';
  thumb.className = 'hop-page-thumb';
  const canvas = document.createElement('canvas');
  canvas.className = 'hop-page-canvas';
  thumb.append(canvas);
  const number = document.createElement('span');
  number.className = 'hop-page-number';
  const actionsBar = document.createElement('div');
  actionsBar.className = 'hop-page-actions';
  const actions = {} as Record<PageItemAction, HTMLButtonElement>;
  for (const { action, glyph, label } of ACTION_BUTTONS) {
    actions[action] = actionButton(action, glyph, label());
    actionsBar.append(actions[action]);
  }
  item.append(number, thumb, actionsBar);
  return { item, thumb, canvas, number, actions };
}

export function updatePageListItem(entry: PageListItem, state: PageItemState): void {
  const label = t('hop.pagePanel.pageLabel', { page: state.pageNumber });
  entry.item.dataset.page = String(state.page);
  entry.item.dataset.section = String(state.section);
  entry.number.textContent = String(state.pageNumber);
  entry.thumb.setAttribute('aria-label', label);
  entry.thumb.title = label;
  entry.canvas.style.aspectRatio = `${Math.max(1, state.width)} / ${Math.max(1, state.height)}`;
  entry.actions['move-up'].disabled = !state.canMoveUp;
  entry.actions['move-down'].disabled = !state.canMoveDown;
  entry.actions.delete.disabled = !state.canDelete;
}
