/**
 * The editable surface of the side canvas: the regular slide canvas (drag, resize, rotate, inline text) mounted on the
 * session's scratch deck. This file only adapts it: fit-to-pane scaling that follows the pane size, an inverse-scale
 * CSS variable so touch handles stay finger sized, and the chart double-click, which opens the chart data sheet.
 */
import type { ChartElement } from '../model/slide-model';
import { createSlideCanvas } from '../ui/slide-canvas';
import { canvasSlide } from './canvas-deck';
import { findElement } from './canvas-elements';
import type { CanvasSession } from './canvas-session';

const MIN_ZOOM = 0.4;
const MAX_ZOOM = 4;

export interface CanvasStageOptions {
  session: CanvasSession;
  /** the deck or the selection changed through the canvas (drag, resize, inline text, click) */
  onChange(): void;
  onEditChart(chart: ChartElement): void;
}

export interface CanvasStage {
  readonly element: HTMLElement;
  render(): void;
  startInlineEdit(id: string): void;
  zoomBy(factor: number): void;
  zoomFit(): void;
  destroy(): void;
}

export function createCanvasStage(options: CanvasStageOptions): CanvasStage {
  const { session } = options;
  let zoom = 1;
  let destroyed = false;

  const canvas = createSlideCanvas(
    {
      onSelect(id) {
        session.select(id);
        options.onChange();
      },
      onBeforeMutate: () => session.beforeMutate(),
      onMutated() {
        session.afterMutate();
        render();
        options.onChange();
      },
    },
    { uidPrefix: 'dc' },
  );
  const viewport = canvas.element;
  viewport.classList.add('hop-dc-viewport');

  /** A re-render rebuilds the stage DOM and would throw away the text the user is typing; it runs after the edit ends. */
  const isEditingText = (): boolean => viewport.querySelector('.hop-sl-inline-editor') !== null;

  function render(): void {
    if (destroyed || isEditingText()) return;
    canvas.render(session.deck, canvasSlide(session.deck), session.selectedId, false, zoom);
    viewport.dataset.bg = session.background;
    const frame = viewport.querySelector<HTMLElement>('.hop-sl-stage-frame');
    const width = frame?.getBoundingClientRect().width ?? 0;
    const scale = width > 0 ? width / session.size.w : 1;
    viewport.style.setProperty('--dc-inv', String(Math.min(4, Math.max(1, 1 / scale))));
  }

  // The slide canvas opens a small dialog for charts; here the shared chart data sheet takes over.
  viewport.addEventListener(
    'dblclick',
    (event) => {
      const node = (event.target as Element | null)?.closest?.('[data-sl-el-id]');
      const element = findElement(session.deck, node?.getAttribute('data-sl-el-id') ?? null);
      if (element?.kind !== 'chart') return;
      event.stopPropagation();
      event.preventDefault();
      options.onEditChart(element);
    },
    true,
  );

  let lastSize = '';
  let frameRequest = 0;
  const observer = typeof ResizeObserver === 'undefined'
    ? null
    : new ResizeObserver(() => {
        const size = `${Math.round(viewport.clientWidth)}x${Math.round(viewport.clientHeight)}`;
        if (size === lastSize) return;
        lastSize = size;
        cancelAnimationFrame(frameRequest);
        frameRequest = requestAnimationFrame(render);
      });
  observer?.observe(viewport);

  return {
    element: viewport,
    render,
    startInlineEdit: (id) => canvas.startInlineEdit(id),
    zoomBy(factor) {
      zoom = Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, zoom * factor));
      render();
    },
    zoomFit() {
      zoom = 1;
      render();
      viewport.scrollTo?.({ left: 0, top: 0 });
    },
    destroy() {
      destroyed = true;
      cancelAnimationFrame(frameRequest);
      observer?.disconnect();
      canvas.destroy();
    },
  };
}
