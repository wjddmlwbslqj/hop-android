import type { CommandDef } from '@/upstream/commands';
import type { EventBus } from '@/upstream/core';
import { showToast } from '@/upstream/ui';
import { t } from '../../hop-i18n';
import {
  applyMixedObjectZOrder,
  type ArrangeOperation,
  type ArrangeTargetRef,
  type ZOrderWasm,
} from '../z-order';

export const TOGGLE_SELECTION_PANE_EVENT = 'hop-toggle-selection-pane';

export const selectionPaneCommand: CommandDef = {
  id: 'view:selection-pane',
  label: t('hop.deck.selectionPane'),
  canExecute: (ctx) => ctx.hasDocument,
  execute(services) {
    services.eventBus.emit(TOGGLE_SELECTION_PANE_EVENT);
  },
};

export type AlignTarget = 'left' | 'center' | 'right' | 'top' | 'middle' | 'bottom';

export interface SelectionObjectItem {
  sec: number;
  ppi: number;
  ci: number;
  type: string;
  x: number;
  y: number;
  width: number;
  height: number;
  plane: number;
  zOrder: number;
  label: string;
}

const PX_TO_HWP = 7200 / 96;

/** Computes aligned X/Y coordinates in page pixel units clamped safely inside page bounds. */
export function computeAlignOffset(
  pageWidth: number,
  pageHeight: number,
  itemRect: { x: number; y: number; width: number; height: number },
  align: AlignTarget,
): { x: number; y: number } {
  const w = Math.max(0, itemRect.width);
  const h = Math.max(0, itemRect.height);
  switch (align) {
    case 'left':
      return { x: 0, y: itemRect.y };
    case 'center':
      return { x: Math.max(0, Math.round((pageWidth - w) / 2)), y: itemRect.y };
    case 'right':
      return { x: Math.max(0, Math.round(pageWidth - w)), y: itemRect.y };
    case 'top':
      return { x: itemRect.x, y: 0 };
    case 'middle':
      return { x: itemRect.x, y: Math.max(0, Math.round((pageHeight - h) / 2)) };
    case 'bottom':
      return { x: itemRect.x, y: Math.max(0, Math.round(pageHeight - h)) };
  }
}

export interface SelectionPaneWasmLike extends ZOrderWasm {
  getPageInfo(pageIndex: number): { width: number; height: number };
}

export interface SelectionPaneInputHandlerLike {
  executeOperation?: (desc: {
    kind: 'snapshot';
    operationType: string;
    operation: (wasm: Record<string, unknown>) => unknown;
  }) => void;
  getSelectedPictureRef?: () => (ArrangeTargetRef & { pageIndex?: number }) | null;
  renderPictureObjectSelection?: () => void;
  renderTableObjectSelection?: () => void;
  cursor?: {
    getPosition?: () => { sectionIndex: number; paragraphIndex: number; charOffset: number };
    getSelectedPictureRef?: () => (ArrangeTargetRef & { pageIndex?: number }) | null;
    enterPictureObjectSelectionDirect?: (
      sec: number,
      ppi: number,
      ci: number,
      pageIndex: number,
      rect: { x: number; y: number; width: number; height: number },
      type: string,
    ) => void;
  };
}

export interface SelectionPaneOptions {
  wasm: SelectionPaneWasmLike;
  eventBus: EventBus;
  hostRow?: HTMLElement | null;
  getInputHandler?: () => SelectionPaneInputHandlerLike | null;
  getCanvasView?: () => { loadDocument?: () => Promise<void> } | null;
}

export interface SelectionPaneController {
  element: HTMLElement;
  toggle(force?: boolean): void;
  isOpen(): boolean;
  refresh(): void;
  destroy(): void;
}

function controlGlyph(type: string): string {
  if (type === 'image') return '🖼';
  if (type === 'table') return '⊞';
  if (type === 'line') return '╱';
  return '◇';
}

export function mountSelectionPane(options: SelectionPaneOptions): SelectionPaneController {
  const hostRow =
    options.hostRow ??
    (typeof document !== 'undefined' ? document.getElementById('hop-editor-row') : null);
  let visible = false;
  let currentPage = 0;
  let selectedItem: SelectionObjectItem | null = null;

  const pane = document.createElement('aside');
  pane.id = 'hop-selection-pane';
  pane.className = 'hop-selection-pane';
  pane.setAttribute('aria-label', t('hop.deck.selectionPane'));
  pane.hidden = true;

  const header = document.createElement('div');
  header.className = 'hop-sp-header';
  const titleEl = document.createElement('span');
  titleEl.className = 'hop-sp-title';
  titleEl.textContent = t('hop.deck.selectionPane');
  const closeBtn = document.createElement('button');
  closeBtn.type = 'button';
  closeBtn.className = 'hop-sp-close';
  closeBtn.textContent = '×';
  closeBtn.setAttribute('aria-label', t('hop.common.close'));
  closeBtn.addEventListener('click', () => toggle(false));
  header.append(titleEl, closeBtn);

  const actions = document.createElement('div');
  actions.className = 'hop-sp-actions';

  const zGroup = document.createElement('div');
  zGroup.className = 'hop-sp-btn-row';
  const alignGroup = document.createElement('div');
  alignGroup.className = 'hop-sp-btn-row';
  actions.append(zGroup, alignGroup);

  const list = document.createElement('div');
  list.className = 'hop-sp-list';

  pane.append(header, actions, list);
  hostRow?.appendChild(pane);

  const readObjectsOnPage = (): SelectionObjectItem[] => {
    if (options.wasm.pageCount <= 0) return [];
    const safePage = Math.max(0, Math.min(options.wasm.pageCount - 1, currentPage));
    const raw = (options.wasm.getPageControlLayout(safePage)?.controls ?? []) as unknown as Array<
      Record<string, unknown>
    >;
    const items: SelectionObjectItem[] = [];
    for (const ctrl of raw) {
      const type = String(ctrl.type ?? '');
      if (!type) continue;
      if (Array.isArray(ctrl.cellPath) && ctrl.cellPath.length > 0) continue;
      const sec = Number(ctrl.secIdx ?? 0);
      const ppi = Number(ctrl.paraIdx ?? -1);
      const ci = Number(ctrl.controlIdx ?? -1);
      if (ppi < 0 || ci < 0) continue;
      items.push({
        sec,
        ppi,
        ci,
        type,
        x: Math.round(Number(ctrl.x ?? 0)),
        y: Math.round(Number(ctrl.y ?? 0)),
        width: Math.round(Number(ctrl.width ?? 0)),
        height: Math.round(Number(ctrl.height ?? 0)),
        plane: Number(ctrl.plane ?? 2),
        zOrder: Number(ctrl.zOrder ?? 0),
        label: `${controlGlyph(type)} ${type.toUpperCase()} #${ppi}:${ci}`,
      });
    }
    return items.reverse();
  };

  const applyZOrder = (op: ArrangeOperation) => {
    if (!selectedItem) return;
    const ih = options.getInputHandler?.();
    const ref: ArrangeTargetRef = {
      sec: selectedItem.sec,
      ppi: selectedItem.ppi,
      ci: selectedItem.ci,
      type: selectedItem.type,
      pageIndex: currentPage,
    };
    const exec = (wasm: ZOrderWasm) => applyMixedObjectZOrder(wasm, ref, op);
    let res = { ok: true, moved: false };
    if (ih?.executeOperation) {
      ih.executeOperation({
        kind: 'snapshot',
        operationType: 'changeZOrder',
        operation: (opWasm) => {
          res = exec(opWasm as unknown as ZOrderWasm);
          return ih.cursor?.getPosition?.() ?? { sectionIndex: ref.sec, paragraphIndex: ref.ppi, charOffset: 0 };
        },
      });
    } else {
      res = exec(options.wasm);
    }
    if (res.moved) {
      options.eventBus.emit('document-changed');
      void options.getCanvasView?.()?.loadDocument?.();
      refresh();
    } else {
      showToast({ message: t('hop.deck.cannotArrange') });
    }
  };

  const applyAlign = (targetAlign: AlignTarget) => {
    if (!selectedItem || options.wasm.pageCount <= 0) return;
    const item = selectedItem;
    const pageInfo = options.wasm.getPageInfo(currentPage);
    const next = computeAlignOffset(pageInfo.width, pageInfo.height, item, targetAlign);
    const ih = options.getInputHandler?.();

    const writeAligned = (w: SelectionPaneWasmLike) => {
      const props =
        item.type === 'image'
          ? w.getPictureProperties?.(item.sec, item.ppi, item.ci)
          : item.type === 'table'
            ? w.getTableProperties?.(item.sec, item.ppi, item.ci)
            : w.getShapeProperties?.(item.sec, item.ppi, item.ci);
      if (!props) return;
      const updated = {
        ...props,
        treatAsChar: false,
        horzRelTo: 'paper',
        vertRelTo: 'paper',
        horzOffset: Math.round(next.x * PX_TO_HWP),
        vertOffset: Math.round(next.y * PX_TO_HWP),
      };
      if (item.type === 'image') w.setPictureProperties?.(item.sec, item.ppi, item.ci, updated);
      else if (item.type === 'table') w.setTableProperties?.(item.sec, item.ppi, item.ci, updated);
      else w.setShapeProperties?.(item.sec, item.ppi, item.ci, updated);
    };

    if (ih?.executeOperation) {
      ih.executeOperation({
        kind: 'snapshot',
        operationType: 'alignObject',
        operation: (opWasm) => {
          writeAligned(opWasm as unknown as SelectionPaneWasmLike);
          return ih.cursor?.getPosition?.() ?? { sectionIndex: item.sec, paragraphIndex: item.ppi, charOffset: 0 };
        },
      });
    } else {
      writeAligned(options.wasm);
      options.eventBus.emit('document-changed');
      void options.getCanvasView?.()?.loadDocument?.();
    }
    refresh();
  };

  const mkToolBtn = (label: string, title: string, onClick: () => void) => {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = 'hop-sp-btn';
    b.textContent = label;
    b.title = title;
    b.addEventListener('click', onClick);
    return b;
  };

  zGroup.append(
    mkToolBtn('⤒', t('command.insert.arrangeFront.registryLabel'), () => applyZOrder('front')),
    mkToolBtn('↑', t('command.insert.arrangeForward.registryLabel'), () => applyZOrder('forward')),
    mkToolBtn('↓', t('command.insert.arrangeBackward.registryLabel'), () => applyZOrder('backward')),
    mkToolBtn('⤓', t('command.insert.arrangeBack.registryLabel'), () => applyZOrder('back')),
  );

  alignGroup.append(
    mkToolBtn('⫷', t('hop.deck.alignLeft'), () => applyAlign('left')),
    mkToolBtn('⫼', t('hop.deck.alignCenter'), () => applyAlign('center')),
    mkToolBtn('⫸', t('hop.deck.alignRight'), () => applyAlign('right')),
    mkToolBtn('⊤', t('hop.deck.alignTop'), () => applyAlign('top')),
    mkToolBtn('┼', t('hop.deck.alignMiddle'), () => applyAlign('middle')),
    mkToolBtn('⊥', t('hop.deck.alignBottom'), () => applyAlign('bottom')),
  );

  const refresh = () => {
    if (!visible) return;
    const items = readObjectsOnPage();
    const ih = options.getInputHandler?.();
    const activeRef = ih?.getSelectedPictureRef?.() ?? ih?.cursor?.getSelectedPictureRef?.() ?? null;
    if (activeRef) {
      selectedItem =
        items.find((it) => it.sec === activeRef.sec && it.ppi === activeRef.ppi && it.ci === activeRef.ci) ??
        selectedItem;
    } else if (selectedItem) {
      selectedItem =
        items.find((it) => it.sec === selectedItem?.sec && it.ppi === selectedItem?.ppi && it.ci === selectedItem?.ci) ??
        items[0] ??
        null;
    } else {
      selectedItem = items[0] ?? null;
    }

    const hasSel = selectedItem !== null;
    actions.classList.toggle('is-disabled', !hasSel);
    list.replaceChildren();

    if (items.length === 0) {
      const empty = document.createElement('div');
      empty.className = 'hop-sp-empty';
      empty.textContent = t('hop.deck.selectionEmpty');
      list.appendChild(empty);
      return;
    }

    for (const item of items) {
      const row = document.createElement('button');
      row.type = 'button';
      const isSelected =
        selectedItem?.sec === item.sec && selectedItem?.ppi === item.ppi && selectedItem?.ci === item.ci;
      row.className = `hop-sp-item${isSelected ? ' is-selected' : ''}`;
      const nameSpan = document.createElement('span');
      nameSpan.className = 'hop-sp-item-name';
      nameSpan.textContent = item.label;
      const dimSpan = document.createElement('span');
      dimSpan.className = 'hop-sp-item-dim';
      dimSpan.textContent = `${item.x},${item.y} (${item.width}×${item.height})`;
      row.append(nameSpan, dimSpan);
      row.addEventListener('click', () => {
        selectedItem = item;
        options.getInputHandler?.()?.cursor?.enterPictureObjectSelectionDirect?.(
          item.sec,
          item.ppi,
          item.ci,
          currentPage,
          { x: item.x, y: item.y, width: item.width, height: item.height },
          item.type,
        );
        options.getInputHandler?.()?.renderPictureObjectSelection?.();
        refresh();
      });
      list.appendChild(row);
    }
  };

  const toggle = (force?: boolean) => {
    visible = typeof force === 'boolean' ? force : !visible;
    pane.hidden = !visible;
    if (visible) refresh();
  };

  const unsubs = [
    options.eventBus.on(TOGGLE_SELECTION_PANE_EVENT, () => toggle()),
    options.eventBus.on('current-page-changed', (page: unknown) => {
      currentPage = Number(page) || 0;
      if (visible) refresh();
    }),
    options.eventBus.on('document-changed', () => {
      if (visible) window.setTimeout(refresh, 50);
    }),
    options.eventBus.on('picture-object-selection-changed', () => {
      if (visible) refresh();
    }),
    options.eventBus.on('document-swapped', () => {
      selectedItem = null;
      if (visible) refresh();
    }),
  ] as unknown as Array<(() => void) | undefined>;

  return {
    element: pane,
    toggle,
    isOpen: () => visible,
    refresh,
    destroy() {
      for (const unsub of unsubs) {
        if (typeof unsub === 'function') unsub();
      }
      pane.remove();
    },
  };
}
