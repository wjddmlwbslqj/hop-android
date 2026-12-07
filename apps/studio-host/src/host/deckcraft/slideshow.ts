import type { CommandDef } from '@/upstream/commands';
import type { EventBus } from '@/upstream/core';
import { MODAL_DIALOG_CLOSED_EVENT } from '@/upstream/ui';
import { t } from '../../hop-i18n';

export type SlideshowTransition = 'none' | 'fade' | 'slide' | 'zoom';
export type SlideshowTool = 'pointer' | 'laser' | 'pen' | 'highlighter';

export const OPEN_SLIDESHOW_EVENT = 'hop-open-slideshow';

export const slideshowCommand: CommandDef = {
  id: 'view:slideshow',
  label: t('hop.deck.slideshow'),
  shortcutLabel: 'Shift+F5',
  canExecute: (ctx) => ctx.hasDocument,
  execute(services, arg?: unknown) {
    const startPage = typeof (arg as { pageIndex?: unknown } | undefined)?.pageIndex === 'number'
      ? (arg as { pageIndex: number }).pageIndex
      : undefined;
    services.eventBus.emit(OPEN_SLIDESHOW_EVENT, { startPage });
  },
};

export interface SlideshowWasmLike {
  readonly pageCount: number;
  getPageInfo(pageIndex: number): { width: number; height: number };
  renderPageToCanvasFiltered(
    pageIndex: number,
    canvas: HTMLCanvasElement,
    scale: number,
    filter?: string,
    mode?: string,
  ): void;
}

export interface SlideshowOptions {
  wasm: SlideshowWasmLike;
  eventBus: EventBus;
}

export interface SlideshowController {
  open(startPage?: number): void;
  close(): void;
  isOpen(): boolean;
  goToPage(index: number): void;
  nextPage(): void;
  prevPage(): void;
  destroy(): void;
}

const NOTES_PREFIX = 'hop.deck.speakerNotes:';

export function clampSlideIndex(index: number, pageCount: number): number {
  if (pageCount <= 0) return 0;
  return Math.max(0, Math.min(pageCount - 1, Math.trunc(index)));
}

export function formatPresenterElapsed(seconds: number): string {
  const safe = Math.max(0, Math.floor(seconds));
  const mm = String(Math.floor(safe / 60)).padStart(2, '0');
  const ss = String(safe % 60).padStart(2, '0');
  return `${mm}:${ss}`;
}

export function loadSpeakerNotes(docKey: string, storage: Pick<Storage, 'getItem'> | null = defaultStorage()): string {
  try {
    return storage?.getItem(`${NOTES_PREFIX}${docKey}`) ?? '';
  } catch {
    return '';
  }
}

export function saveSpeakerNotes(
  docKey: string,
  notes: string,
  storage: Pick<Storage, 'setItem'> | null = defaultStorage(),
): void {
  try {
    storage?.setItem(`${NOTES_PREFIX}${docKey}`, notes);
  } catch {
    // Ignore quota errors on restricted WebViews.
  }
}

function defaultStorage(): Storage | null {
  try {
    return typeof localStorage === 'undefined' ? null : localStorage;
  } catch {
    return null;
  }
}

export function mountSlideshow(options: SlideshowOptions): SlideshowController {
  let currentPage = 0;
  let currentDocPage = 0;
  let transition: SlideshowTransition = 'fade';
  let tool: SlideshowTool = 'pointer';
  let blankMode: 'none' | 'black' | 'white' = 'none';
  let gridOpen = false;
  let notesOpen = false;
  let timerSeconds = 0;
  let timerPaused = false;
  let timerHandle: number | null = null;
  let docKey = 'default';

  let overlayEl: HTMLDivElement | null = null;
  let stageWrapEl: HTMLDivElement | null = null;
  let stageCanvas: HTMLCanvasElement | null = null;
  let inkCanvas: HTMLCanvasElement | null = null;
  let laserDotEl: HTMLDivElement | null = null;
  let blankEl: HTMLDivElement | null = null;
  let gridEl: HTMLDivElement | null = null;
  let notesDrawerEl: HTMLDivElement | null = null;
  let notesInputEl: HTMLTextAreaElement | null = null;
  let pageLabelEl: HTMLSpanElement | null = null;
  let timerLabelEl: HTMLSpanElement | null = null;
  let toolButtons = new Map<SlideshowTool, HTMLButtonElement>();
  let keyHandler: ((e: KeyboardEvent) => void) | null = null;
  let resizeHandler: (() => void) | null = null;
  let touchStartX: number | null = null;

  const stopTimer = () => {
    if (timerHandle !== null) {
      window.clearInterval(timerHandle);
      timerHandle = null;
    }
  };

  const renderBlank = () => {
    if (!blankEl) return;
    blankEl.hidden = blankMode === 'none';
    blankEl.dataset.blank = blankMode;
  };

  const syncToolButtons = () => {
    for (const [key, btn] of toolButtons) {
      btn.classList.toggle('is-active', key === tool);
    }
    if (overlayEl) overlayEl.dataset.tool = tool;
    if (laserDotEl && tool !== 'laser') laserDotEl.hidden = true;
  };

  const renderCurrentSlide = (animate = false) => {
    if (!stageCanvas || !stageWrapEl || !inkCanvas) return;
    const total = options.wasm.pageCount;
    if (total <= 0) return;
    currentPage = clampSlideIndex(currentPage, total);

    const info = options.wasm.getPageInfo(currentPage);
    const wrapRect = stageWrapEl.getBoundingClientRect();
    const availW = Math.max(320, (wrapRect.width || window.innerWidth) - 48);
    const availH = Math.max(240, (wrapRect.height || window.innerHeight - 96) - 32);
    const cssScale = Math.min(availW / Math.max(1, info.width), availH / Math.max(1, info.height));
    const dpr = Math.min(window.devicePixelRatio || 1, 2);

    try {
      options.wasm.renderPageToCanvasFiltered(currentPage, stageCanvas, cssScale * dpr, 'all', 'screen');
    } catch (err) {
      console.warn('[slideshow] slide render failed:', err);
    }

    const cssW = Math.round(info.width * cssScale);
    const cssH = Math.round(info.height * cssScale);
    stageCanvas.style.width = `${cssW}px`;
    stageCanvas.style.height = `${cssH}px`;

    inkCanvas.width = Math.max(1, Math.round(cssW * dpr));
    inkCanvas.height = Math.max(1, Math.round(cssH * dpr));
    inkCanvas.style.width = `${cssW}px`;
    inkCanvas.style.height = `${cssH}px`;

    if (animate && transition !== 'none') {
      stageCanvas.classList.remove('is-tr-fade', 'is-tr-slide', 'is-tr-zoom');
      void stageCanvas.offsetWidth;
      stageCanvas.classList.add(`is-tr-${transition}`);
    }
    if (pageLabelEl) {
      pageLabelEl.textContent = `${currentPage + 1} / ${total}`;
    }
  };

  const renderGrid = () => {
    if (!gridEl) return;
    gridEl.hidden = !gridOpen;
    if (!gridOpen) return;
    gridEl.replaceChildren();
    const total = options.wasm.pageCount;
    for (let i = 0; i < total; i += 1) {
      const tile = document.createElement('button');
      tile.type = 'button';
      tile.className = `hop-ss-grid-tile${i === currentPage ? ' is-current' : ''}`;
      tile.dataset.slideIndex = String(i);
      const thumb = document.createElement('canvas');
      thumb.className = 'hop-ss-grid-thumb';
      const info = options.wasm.getPageInfo(i);
      const scale = 180 / Math.max(1, info.width);
      try {
        options.wasm.renderPageToCanvasFiltered(i, thumb, scale, 'all', 'screen');
      } catch {
        // Ignore single-tile failure in grid preview.
      }
      const cap = document.createElement('span');
      cap.className = 'hop-ss-grid-num';
      cap.textContent = String(i + 1);
      tile.append(thumb, cap);
      tile.addEventListener('click', () => {
        gridOpen = false;
        renderGrid();
        goToPage(i);
      });
      gridEl.appendChild(tile);
    }
  };

  const goToPage = (index: number) => {
    const total = options.wasm.pageCount;
    if (total <= 0) return;
    const clamped = clampSlideIndex(index, total);
    blankMode = 'none';
    renderBlank();
    const changed = clamped !== currentPage;
    currentPage = clamped;
    renderCurrentSlide(changed);
  };

  const nextPage = () => {
    if (currentPage < options.wasm.pageCount - 1) goToPage(currentPage + 1);
  };

  const prevPage = () => {
    if (currentPage > 0) goToPage(currentPage - 1);
  };

  const clearInk = () => {
    if (!inkCanvas) return;
    const ctx = inkCanvas.getContext('2d');
    ctx?.clearRect(0, 0, inkCanvas.width, inkCanvas.height);
  };

  const close = () => {
    stopTimer();
    if (keyHandler) {
      document.removeEventListener('keydown', keyHandler, true);
      keyHandler = null;
    }
    if (resizeHandler) {
      window.removeEventListener('resize', resizeHandler);
      resizeHandler = null;
    }
    if (overlayEl) {
      overlayEl.remove();
      overlayEl = null;
      stageWrapEl = null;
      stageCanvas = null;
      inkCanvas = null;
      laserDotEl = null;
      blankEl = null;
      gridEl = null;
      notesDrawerEl = null;
      notesInputEl = null;
      pageLabelEl = null;
      timerLabelEl = null;
      toolButtons.clear();
      document.dispatchEvent(new CustomEvent(MODAL_DIALOG_CLOSED_EVENT));
    }
  };

  const attachInkAndLaser = (canvas: HTMLCanvasElement, dot: HTMLDivElement) => {
    let drawing = false;
    const coords = (e: PointerEvent) => {
      const rect = canvas.getBoundingClientRect();
      return {
        cssX: e.clientX - rect.left,
        cssY: e.clientY - rect.top,
        x: ((e.clientX - rect.left) / Math.max(1, rect.width)) * canvas.width,
        y: ((e.clientY - rect.top) / Math.max(1, rect.height)) * canvas.height,
      };
    };

    canvas.addEventListener('pointerdown', (e) => {
      if (tool === 'pen' || tool === 'highlighter') {
        e.preventDefault();
        drawing = true;
        canvas.setPointerCapture?.(e.pointerId);
        const { x, y } = coords(e);
        const ctx = canvas.getContext('2d');
        if (!ctx) return;
        ctx.save();
        ctx.beginPath();
        ctx.moveTo(x, y);
        ctx.lineCap = 'round';
        ctx.lineJoin = 'round';
        ctx.strokeStyle = tool === 'highlighter' ? 'rgba(250, 204, 21, 0.45)' : '#ef4444';
        ctx.lineWidth = tool === 'highlighter' ? 18 : 4;
        return;
      }
      if (tool === 'pointer' && e.button === 0 && e.pointerType === 'mouse') {
        nextPage();
      }
    });

    canvas.addEventListener('pointermove', (e) => {
      if (tool === 'laser') {
        const rect = canvas.getBoundingClientRect();
        dot.hidden = false;
        dot.style.left = `${e.clientX - rect.left}px`;
        dot.style.top = `${e.clientY - rect.top}px`;
        return;
      }
      if (!drawing || (tool !== 'pen' && tool !== 'highlighter')) return;
      const { x, y } = coords(e);
      const ctx = canvas.getContext('2d');
      if (!ctx) return;
      ctx.lineTo(x, y);
      ctx.stroke();
    });

    const endStroke = () => {
      if (!drawing) return;
      drawing = false;
      const ctx = canvas.getContext('2d');
      ctx?.restore();
    };
    canvas.addEventListener('pointerup', endStroke);
    canvas.addEventListener('pointercancel', endStroke);
    canvas.addEventListener('pointerleave', () => {
      dot.hidden = true;
      endStroke();
    });
  };

  const open = (startPage?: number) => {
    if (typeof document === 'undefined' || options.wasm.pageCount <= 0) return;
    close();

    currentPage = clampSlideIndex(startPage ?? currentDocPage, options.wasm.pageCount);
    blankMode = 'none';
    gridOpen = false;
    notesOpen = false;
    timerSeconds = 0;
    timerPaused = false;
    tool = 'pointer';

    const overlay = document.createElement('div');
    overlay.id = 'hop-slideshow-overlay';
    overlay.className = 'hop-slideshow-overlay';
    overlay.setAttribute('role', 'dialog');
    overlay.setAttribute('aria-modal', 'true');
    overlay.setAttribute('aria-label', t('hop.deck.slideshow'));

    const stageWrap = document.createElement('div');
    stageWrap.className = 'hop-ss-stage-wrap';

    const frame = document.createElement('div');
    frame.className = 'hop-ss-frame';

    const canvas = document.createElement('canvas');
    canvas.className = 'hop-ss-canvas';
    const ink = document.createElement('canvas');
    ink.className = 'hop-ss-ink-canvas';
    const dot = document.createElement('div');
    dot.className = 'hop-ss-laser-dot';
    dot.hidden = true;

    frame.append(canvas, ink, dot);
    stageWrap.appendChild(frame);

    const blank = document.createElement('div');
    blank.className = 'hop-ss-blank';
    blank.hidden = true;
    blank.addEventListener('click', () => {
      blankMode = 'none';
      renderBlank();
    });

    const grid = document.createElement('div');
    grid.className = 'hop-ss-grid';
    grid.hidden = true;

    const notesDrawer = document.createElement('div');
    notesDrawer.className = 'hop-ss-notes-drawer';
    notesDrawer.hidden = true;
    const notesTitle = document.createElement('div');
    notesTitle.className = 'hop-ss-notes-title';
    notesTitle.textContent = t('hop.deck.speakerNotes');
    const notesTa = document.createElement('textarea');
    notesTa.className = 'hop-ss-notes-input';
    notesTa.placeholder = t('hop.deck.speakerNotesPlaceholder');
    notesTa.value = loadSpeakerNotes(docKey);
    notesTa.addEventListener('input', () => saveSpeakerNotes(docKey, notesTa.value));
    notesDrawer.append(notesTitle, notesTa);

    const hud = document.createElement('div');
    hud.className = 'hop-ss-hud';

    const mkBtn = (label: string, title: string, onClick: () => void, cls = ''): HTMLButtonElement => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `hop-ss-btn${cls ? ` ${cls}` : ''}`;
      btn.textContent = label;
      btn.title = title;
      btn.addEventListener('click', onClick);
      return btn;
    };

    const prevBtn = mkBtn('◀', t('hop.deck.prevSlide'), prevPage);
    const pageSpan = document.createElement('span');
    pageSpan.className = 'hop-ss-counter';
    const nextBtn = mkBtn('▶', t('hop.deck.nextSlide'), nextPage);

    const transSelect = document.createElement('select');
    transSelect.className = 'hop-ss-select';
    transSelect.title = t('hop.deck.transition');
    for (const [val, key] of [
      ['none', 'hop.deck.transitionNone'],
      ['fade', 'hop.deck.transitionFade'],
      ['slide', 'hop.deck.transitionSlide'],
      ['zoom', 'hop.deck.transitionZoom'],
    ] as const) {
      const opt = document.createElement('option');
      opt.value = val;
      opt.textContent = t(key);
      transSelect.appendChild(opt);
    }
    transSelect.value = transition;
    transSelect.addEventListener('change', () => {
      transition = transSelect.value as SlideshowTransition;
    });

    const toggleTool = (nextTool: SlideshowTool) => {
      tool = tool === nextTool ? 'pointer' : nextTool;
      syncToolButtons();
    };
    const laserBtn = mkBtn('●', t('hop.deck.laserPointer'), () => toggleTool('laser'));
    const penBtn = mkBtn('✎', t('hop.deck.inkPen'), () => toggleTool('pen'));
    const hlBtn = mkBtn('🖍', t('hop.deck.highlighter'), () => toggleTool('highlighter'));
    const clearInkBtn = mkBtn('⌫', t('hop.deck.clearInk'), clearInk);
    toolButtons.set('laser', laserBtn);
    toolButtons.set('pen', penBtn);
    toolButtons.set('highlighter', hlBtn);

    const gridBtn = mkBtn('⊞', t('hop.deck.allSlides'), () => {
      gridOpen = !gridOpen;
      renderGrid();
    });
    const blackBtn = mkBtn('⬛', t('hop.deck.blankBlack'), () => {
      blankMode = blankMode === 'black' ? 'none' : 'black';
      renderBlank();
    });
    const notesBtn = mkBtn('📝', t('hop.deck.speakerNotes'), () => {
      notesOpen = !notesOpen;
      notesDrawer.hidden = !notesOpen;
    });

    const timerSpan = document.createElement('span');
    timerSpan.className = 'hop-ss-timer';
    timerSpan.textContent = formatPresenterElapsed(0);
    timerSpan.title = t('hop.deck.timerReset');
    timerSpan.addEventListener('click', () => {
      timerPaused = !timerPaused;
    });

    const exitBtn = mkBtn(t('hop.deck.exitShow'), t('hop.deck.exitShow'), close, 'is-exit');

    hud.append(
      prevBtn,
      pageSpan,
      nextBtn,
      transSelect,
      gridBtn,
      laserBtn,
      penBtn,
      hlBtn,
      clearInkBtn,
      blackBtn,
      notesBtn,
      timerSpan,
      exitBtn,
    );

    overlay.append(stageWrap, blank, grid, notesDrawer, hud);
    document.body.appendChild(overlay);

    overlayEl = overlay;
    stageWrapEl = stageWrap;
    stageCanvas = canvas;
    inkCanvas = ink;
    laserDotEl = dot;
    blankEl = blank;
    gridEl = grid;
    notesDrawerEl = notesDrawer;
    notesInputEl = notesTa;
    pageLabelEl = pageSpan;
    timerLabelEl = timerSpan;

    syncToolButtons();
    attachInkAndLaser(ink, dot);
    renderCurrentSlide(false);

    stageWrap.addEventListener('touchstart', (e) => {
      if (tool !== 'pointer') return;
      touchStartX = e.touches[0]?.clientX ?? null;
    }, { passive: true });
    stageWrap.addEventListener('touchend', (e) => {
      if (tool !== 'pointer' || touchStartX === null) return;
      const endX = e.changedTouches[0]?.clientX ?? touchStartX;
      const dx = endX - touchStartX;
      touchStartX = null;
      if (dx < -48) nextPage();
      else if (dx > 48) prevPage();
    }, { passive: true });

    timerHandle = window.setInterval(() => {
      if (timerPaused) return;
      timerSeconds += 1;
      if (timerLabelEl) timerLabelEl.textContent = formatPresenterElapsed(timerSeconds);
    }, 1000);

    resizeHandler = () => renderCurrentSlide(false);
    window.addEventListener('resize', resizeHandler);

    keyHandler = (e: KeyboardEvent) => {
      if (e.target === notesInputEl) {
        if (e.key === 'Escape') {
          e.preventDefault();
          e.stopPropagation();
          notesOpen = false;
          if (notesDrawerEl) notesDrawerEl.hidden = true;
        }
        return;
      }
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        if (gridOpen) {
          gridOpen = false;
          renderGrid();
        } else if (blankMode !== 'none') {
          blankMode = 'none';
          renderBlank();
        } else {
          close();
        }
        return;
      }
      if (e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' ') {
        e.preventDefault();
        e.stopPropagation();
        nextPage();
      } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
        e.preventDefault();
        e.stopPropagation();
        prevPage();
      } else if (e.key === 'Home') {
        e.preventDefault();
        goToPage(0);
      } else if (e.key === 'End') {
        e.preventDefault();
        goToPage(options.wasm.pageCount - 1);
      } else if (e.key === 'b' || e.key === 'B') {
        e.preventDefault();
        blankMode = blankMode === 'black' ? 'none' : 'black';
        renderBlank();
      } else if (e.key === 'w' || e.key === 'W') {
        e.preventDefault();
        blankMode = blankMode === 'white' ? 'none' : 'white';
        renderBlank();
      } else if (e.key === 'g' || e.key === 'G') {
        e.preventDefault();
        gridOpen = !gridOpen;
        renderGrid();
      } else if (e.key === 'l' || e.key === 'L') {
        e.preventDefault();
        toggleTool('laser');
      } else if (e.key === 'p' || e.key === 'P') {
        e.preventDefault();
        toggleTool('pen');
      } else if (e.key === 'h' || e.key === 'H') {
        e.preventDefault();
        toggleTool('highlighter');
      } else if (e.key === 'e' || e.key === 'E') {
        e.preventDefault();
        clearInk();
      } else if (e.key === 'n' || e.key === 'N') {
        e.preventDefault();
        notesOpen = !notesOpen;
        if (notesDrawerEl) notesDrawerEl.hidden = !notesOpen;
      }
    };
    document.addEventListener('keydown', keyHandler, true);
  };

  const unsubs = [
    options.eventBus.on(OPEN_SLIDESHOW_EVENT, (payload: unknown) => {
      const p = payload as { startPage?: number } | undefined;
      open(p?.startPage);
    }),
    options.eventBus.on('current-page-changed', (page: unknown) => {
      currentDocPage = Number(page) || 0;
    }),
    options.eventBus.on('document-loaded', (payload: unknown) => {
      const info = payload as { fileName?: string; pageCount?: number } | undefined;
      docKey = info?.fileName || `doc-${info?.pageCount ?? 0}`;
    }),
  ] as unknown as Array<(() => void) | undefined>;

  return {
    open,
    close,
    isOpen: () => overlayEl !== null,
    goToPage,
    nextPage,
    prevPage,
    destroy() {
      close();
      for (const unsub of unsubs) {
        if (typeof unsub === 'function') unsub();
      }
    },
  };
}
