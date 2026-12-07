import type { CommandDispatcher, CommandDef } from '@/upstream/commands';
import type { EventBus } from '@/upstream/core';
import { MODAL_DIALOG_CLOSED_EVENT } from '@/upstream/ui';
import { t } from '../../hop-i18n';

export const OPEN_SLIDE_SORTER_EVENT = 'hop-open-slide-sorter';

export const slideSorterCommand: CommandDef = {
  id: 'view:slide-sorter',
  label: t('hop.deck.slideSorter'),
  canExecute: (ctx) => ctx.hasDocument,
  execute(services) {
    services.eventBus.emit(OPEN_SLIDE_SORTER_EVENT);
  },
};

export interface SlideSorterWasmLike {
  readonly pageCount: number;
  getPageInfo(pageIndex: number): { width: number; height: number; sectionIndex?: number };
  renderPageToCanvasFiltered(
    pageIndex: number,
    canvas: HTMLCanvasElement,
    scale: number,
    filter?: string,
    mode?: string,
  ): void;
}

export interface SlideSorterOptions {
  wasm: SlideSorterWasmLike;
  eventBus: EventBus;
  dispatcher: CommandDispatcher;
  getCanvasView?: () => { scrollToPage?: (pageIndex: number) => void } | null;
}

export interface SlideSorterController {
  open(): void;
  close(): void;
  isOpen(): boolean;
  refresh(): void;
  destroy(): void;
}

export function mountSlideSorter(options: SlideSorterOptions): SlideSorterController {
  let overlayEl: HTMLDivElement | null = null;
  let gridEl: HTMLDivElement | null = null;
  let selectedPage = 0;
  let tileWidth = 200;
  let keyHandler: ((e: KeyboardEvent) => void) | null = null;
  let dragFromIndex: number | null = null;

  const jumpToPage = (pageIndex: number) => {
    options.getCanvasView?.()?.scrollToPage?.(pageIndex);
    close();
  };

  const renderTiles = () => {
    if (!gridEl) return;
    const total = options.wasm.pageCount;
    selectedPage = Math.max(0, Math.min(Math.max(0, total - 1), selectedPage));
    gridEl.style.setProperty('--hop-sorter-tile-w', `${tileWidth}px`);
    gridEl.replaceChildren();

    for (let i = 0; i < total; i += 1) {
      const tile = document.createElement('div');
      tile.className = `hop-sorter-tile${i === selectedPage ? ' is-selected' : ''}`;
      tile.dataset.pageIndex = String(i);
      tile.draggable = true;

      const thumbWrap = document.createElement('div');
      thumbWrap.className = 'hop-sorter-thumb-wrap';
      const canvas = document.createElement('canvas');
      canvas.className = 'hop-sorter-thumb';
      const info = options.wasm.getPageInfo(i);
      const scale = tileWidth / Math.max(1, info.width);
      try {
        options.wasm.renderPageToCanvasFiltered(i, canvas, scale, 'all', 'screen');
      } catch {
        // Ignore single thumbnail error.
      }
      thumbWrap.appendChild(canvas);

      const meta = document.createElement('div');
      meta.className = 'hop-sorter-meta';
      const num = document.createElement('span');
      num.className = 'hop-sorter-num';
      num.textContent = String(i + 1);
      const actions = document.createElement('span');
      actions.className = 'hop-sorter-tile-actions';

      const mkTileBtn = (glyph: string, title: string, onClick: () => void) => {
        const b = document.createElement('button');
        b.type = 'button';
        b.className = 'hop-sorter-icon-btn';
        b.textContent = glyph;
        b.title = title;
        b.addEventListener('click', (e) => {
          e.stopPropagation();
          onClick();
        });
        return b;
      };

      actions.append(
        mkTileBtn('←', t('hop.deck.moveEarlier'), () => {
          if (i > 0) {
            selectedPage = i - 1;
            options.dispatcher.dispatch('page:move', { fromPageIndex: i, toPageIndex: i - 1 });
          }
        }),
        mkTileBtn('→', t('hop.deck.moveLater'), () => {
          if (i < total - 1) {
            selectedPage = i + 1;
            options.dispatcher.dispatch('page:move', { fromPageIndex: i, toPageIndex: i + 1 });
          }
        }),
        mkTileBtn('⧉', t('hop.deck.duplicateSlide'), () => {
          selectedPage = i + 1;
          options.dispatcher.dispatch('page:duplicate', { pageIndex: i });
        }),
        mkTileBtn('✕', t('hop.deck.deleteSlide'), () => {
          options.dispatcher.dispatch('page:delete', { pageIndex: i });
        }),
      );
      meta.append(num, actions);

      tile.append(thumbWrap, meta);
      tile.addEventListener('click', () => {
        selectedPage = i;
        renderTiles();
      });
      tile.addEventListener('dblclick', () => jumpToPage(i));
      tile.addEventListener('dragstart', () => {
        dragFromIndex = i;
        tile.classList.add('is-dragging');
      });
      tile.addEventListener('dragend', () => {
        dragFromIndex = null;
        tile.classList.remove('is-dragging');
      });
      tile.addEventListener('dragover', (e) => {
        e.preventDefault();
        tile.classList.add('is-drag-over');
      });
      tile.addEventListener('dragleave', () => tile.classList.remove('is-drag-over'));
      tile.addEventListener('drop', (e) => {
        e.preventDefault();
        tile.classList.remove('is-drag-over');
        if (dragFromIndex !== null && dragFromIndex !== i) {
          selectedPage = i;
          options.dispatcher.dispatch('page:move', { fromPageIndex: dragFromIndex, toPageIndex: i });
        }
        dragFromIndex = null;
      });
      gridEl.appendChild(tile);
    }
  };

  const close = () => {
    if (keyHandler) {
      document.removeEventListener('keydown', keyHandler);
      keyHandler = null;
    }
    if (overlayEl) {
      overlayEl.remove();
      overlayEl = null;
      gridEl = null;
      document.dispatchEvent(new CustomEvent(MODAL_DIALOG_CLOSED_EVENT));
    }
  };

  const open = () => {
    if (typeof document === 'undefined' || options.wasm.pageCount <= 0) return;
    close();

    const overlay = document.createElement('div');
    overlay.id = 'hop-slide-sorter';
    overlay.className = 'hop-slide-sorter';
    overlay.setAttribute('role', 'dialog');
    overlay.setAttribute('aria-modal', 'true');
    overlay.setAttribute('aria-label', t('hop.deck.slideSorter'));

    const header = document.createElement('div');
    header.className = 'hop-sorter-header';

    const titleEl = document.createElement('h2');
    titleEl.className = 'hop-sorter-title';
    titleEl.textContent = t('hop.deck.slideSorter');

    const bar = document.createElement('div');
    bar.className = 'hop-sorter-toolbar';

    const mkAction = (label: string, onClick: () => void, primary = false) => {
      const b = document.createElement('button');
      b.type = 'button';
      b.className = `hop-dc-btn${primary ? ' is-primary' : ''}`;
      b.textContent = label;
      b.addEventListener('click', onClick);
      return b;
    };

    const addBtn = mkAction(`+ ${t('hop.deck.addSlide')}`, () => {
      options.dispatcher.dispatch('page:add-after', { pageIndex: selectedPage });
    });
    const editBtn = mkAction(t('hop.deck.editSlide'), () => jumpToPage(selectedPage));
    const showBtn = mkAction(
      `▶ ${t('hop.deck.startFromSlide')}`,
      () => {
        const start = selectedPage;
        close();
        options.dispatcher.dispatch('view:slideshow', { pageIndex: start });
      },
      true,
    );

    const zoomSlider = document.createElement('input');
    zoomSlider.type = 'range';
    zoomSlider.className = 'hop-sorter-zoom';
    zoomSlider.min = '120';
    zoomSlider.max = '320';
    zoomSlider.step = '20';
    zoomSlider.value = String(tileWidth);
    zoomSlider.setAttribute('aria-label', t('hop.deck.tileSize'));
    zoomSlider.addEventListener('input', () => {
      tileWidth = Number(zoomSlider.value) || 200;
      renderTiles();
    });

    const closeBtn = mkAction(t('hop.common.close'), close);
    bar.append(addBtn, editBtn, showBtn, zoomSlider, closeBtn);
    header.append(titleEl, bar);

    const grid = document.createElement('div');
    grid.className = 'hop-sorter-grid';

    overlay.append(header, grid);
    document.body.appendChild(overlay);
    overlayEl = overlay;
    gridEl = grid;

    renderTiles();

    keyHandler = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        close();
      }
    };
    document.addEventListener('keydown', keyHandler);
  };

  const unsubs = [
    options.eventBus.on(OPEN_SLIDE_SORTER_EVENT, () => open()),
    options.eventBus.on('current-page-changed', (page: unknown) => {
      selectedPage = Number(page) || 0;
    }),
    options.eventBus.on('document-changed', () => {
      if (overlayEl) window.setTimeout(() => renderTiles(), 40);
    }),
    options.eventBus.on('document-view-loaded', () => {
      if (overlayEl) window.setTimeout(() => renderTiles(), 40);
    }),
  ] as unknown as Array<(() => void) | undefined>;

  return {
    open,
    close,
    isOpen: () => overlayEl !== null,
    refresh: renderTiles,
    destroy() {
      close();
      for (const unsub of unsubs) {
        if (typeof unsub === 'function') unsub();
      }
    },
  };
}
