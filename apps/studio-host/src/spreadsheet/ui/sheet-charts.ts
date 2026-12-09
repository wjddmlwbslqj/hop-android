import { buildChartSvgMarkup } from '../../charts/chart-svg-markup';
import { sheetChartTypeToKind, type ChartSpec as RenderSpec } from '../../charts/chart-spec';
import { t } from '../../hop-i18n';
import type { ChartSpec, Worksheet } from '../engine/workbook-model';
import { CHART_TYPE_CYCLE, chartTypeLabel } from './sheet-chart-labels';

export type ChartSendTarget = 'slide' | 'doc';

export interface ChartsLayerCallbacks {
  onMutateChart: (chartId: string, mutate: (spec: ChartSpec) => ChartSpec) => void;
  onDeleteChart: (chartId: string) => void;
  /** The neutral spec a card draws (series resolved against the live workbook). */
  getChartSpec?: (chart: ChartSpec) => RenderSpec;
  getSelectedChartId?: () => string | null;
  onSelectChart?: (chartId: string | null) => void;
  onSendChart?: (chartId: string, target: ChartSendTarget) => void;
}

const MIN_CARD_WIDTH = 220;
const MIN_CARD_HEIGHT = 150;

/** The markup comes from the escaping/whitelisting chart renderer; parsing it as SVG never runs script. */
function parseSvg(markup: string): SVGSVGElement | null {
  const doc = new DOMParser().parseFromString(markup, 'image/svg+xml');
  const root = doc.documentElement;
  if (!root || root.nodeName.toLowerCase() !== 'svg' || doc.querySelector('parsererror')) return null;
  return document.importNode(root, true) as unknown as SVGSVGElement;
}

function fallbackSpec(chart: ChartSpec): RenderSpec {
  return { kind: sheetChartTypeToKind(chart.type), title: chart.title, categories: [], series: [] };
}

function paintBody(body: HTMLElement, chart: ChartSpec, cb: ChartsLayerCallbacks): void {
  const spec = cb.getChartSpec ? cb.getChartSpec(chart) : fallbackSpec(chart);
  // The card header already shows (and edits) the title, so the drawing leaves it out.
  const markup = buildChartSvgMarkup(
    { ...spec, title: '' },
    { width: Math.max(180, chart.width - 12), height: Math.max(120, chart.height - 34) },
  );
  const svg = parseSvg(markup);
  body.replaceChildren(...(svg ? [svg] : []));
}

function headButton(label: string, title: string, action: string, onClick: () => void): HTMLButtonElement {
  const btn = document.createElement('button');
  btn.type = 'button';
  btn.className = 'hop-sh-chart-btn';
  btn.dataset.chartAction = action;
  btn.textContent = label;
  btn.title = title;
  btn.setAttribute('aria-label', title);
  btn.addEventListener('click', (e) => {
    e.stopPropagation();
    onClick();
  });
  return btn;
}

/** Double-click on the title: edit it in place (Enter / blur commits, Escape cancels). */
function beginTitleEdit(titleEl: HTMLElement, chart: ChartSpec, cb: ChartsLayerCallbacks): void {
  const input = document.createElement('input');
  input.type = 'text';
  input.className = 'hop-sh-chart-title-input';
  input.value = chart.title;
  input.setAttribute('aria-label', t('hop.sheetSend.chartTitleInput'));
  let done = false;
  const finish = (commit: boolean) => {
    if (done) return;
    done = true;
    const next = input.value.trim();
    if (commit && next !== chart.title) cb.onMutateChart(chart.id, (prev) => ({ ...prev, title: next }));
    else input.replaceWith(titleEl);
  };
  input.addEventListener('keydown', (e) => {
    e.stopPropagation();
    if (e.isComposing || e.keyCode === 229) return;
    if (e.key === 'Enter') finish(true);
    else if (e.key === 'Escape') finish(false);
  });
  input.addEventListener('blur', () => finish(true));
  input.addEventListener('pointerdown', (e) => e.stopPropagation());
  titleEl.replaceWith(input);
  input.focus();
  input.select();
}

function buildHead(chart: ChartSpec, cb: ChartsLayerCallbacks): HTMLDivElement {
  const head = document.createElement('div');
  head.className = 'hop-sh-chart-head';
  const titleEl = document.createElement('span');
  titleEl.className = 'hop-sh-chart-title';
  titleEl.textContent = chart.title || chart.dataRange;
  titleEl.title = t('hop.sheetSend.chartTitleEdit');
  titleEl.addEventListener('dblclick', (e) => {
    e.stopPropagation();
    beginTitleEdit(titleEl, chart, cb);
  });

  const cycleType = () => {
    const next = CHART_TYPE_CYCLE[(CHART_TYPE_CYCLE.indexOf(chart.type) + 1) % CHART_TYPE_CYCLE.length];
    cb.onMutateChart(chart.id, (prev) => ({ ...prev, type: next }));
  };
  head.append(titleEl, headButton(chartTypeLabel(chart.type), t('hop.sheetSend.chartTypeTip'), 'type', cycleType));
  const send = cb.onSendChart;
  if (send) {
    head.append(
      headButton('📽', t('hop.sheetSend.cardToSlide'), 'send-slide', () => send(chart.id, 'slide')),
      headButton('📄', t('hop.sheetSend.cardToDoc'), 'send-doc', () => send(chart.id, 'doc')),
    );
  }
  head.append(headButton('×', t('hop.sheetSend.chartDelete'), 'delete', () => cb.onDeleteChart(chart.id)));
  return head;
}

/**
 * Pointer drag shared by "move" (header) and "resize" (corner handle), for mouse, pen and touch. The
 * handle captures the pointer so the drag keeps its events outside the card; a pointercancel (the browser
 * took the touch for a pan, a system gesture) or a lost capture restores the card instead of leaving the
 * drag half-done. The handles carry `touch-action: none` (CSS) so a touch drag is not taken for a pan.
 */
function trackDrag(
  e: PointerEvent,
  preview: (dx: number, dy: number) => void,
  commit: (dx: number, dy: number) => void,
): void {
  e.preventDefault();
  const handle = e.currentTarget as HTMLElement;
  const { pointerId } = e;
  const startX = e.clientX;
  const startY = e.clientY;
  try {
    handle.setPointerCapture(pointerId);
  } catch {
    // A synthetic or already released pointer cannot be captured; the window listeners still follow it.
  }
  const onMove = (ev: PointerEvent) => {
    if (ev.pointerId === pointerId) preview(ev.clientX - startX, ev.clientY - startY);
  };
  const stop = () => {
    window.removeEventListener('pointermove', onMove);
    window.removeEventListener('pointerup', onUp);
    window.removeEventListener('pointercancel', onCancel);
    handle.removeEventListener('lostpointercapture', onCancel);
  };
  const onUp = (ev: PointerEvent) => {
    if (ev.pointerId !== pointerId) return;
    stop();
    commit(ev.clientX - startX, ev.clientY - startY);
  };
  const onCancel = (ev: PointerEvent) => {
    if (ev.pointerId !== pointerId) return;
    stop();
    preview(0, 0);
  };
  window.addEventListener('pointermove', onMove);
  window.addEventListener('pointerup', onUp);
  window.addEventListener('pointercancel', onCancel);
  handle.addEventListener('lostpointercapture', onCancel);
}

function bindMove(head: HTMLElement, card: HTMLElement, chart: ChartSpec, cb: ChartsLayerCallbacks): void {
  head.addEventListener('pointerdown', (e) => {
    if ((e.target as HTMLElement).closest('button, input')) return;
    trackDrag(
      e,
      (dx, dy) => {
        card.style.left = `${Math.max(0, chart.x + dx)}px`;
        card.style.top = `${Math.max(0, chart.y + dy)}px`;
      },
      (dx, dy) => {
        const x = Math.max(0, Math.round(chart.x + dx));
        const y = Math.max(0, Math.round(chart.y + dy));
        if (x !== chart.x || y !== chart.y) cb.onMutateChart(chart.id, (prev) => ({ ...prev, x, y }));
      },
    );
  });
}

function bindResize(handle: HTMLElement, card: HTMLElement, chart: ChartSpec, cb: ChartsLayerCallbacks): void {
  handle.addEventListener('pointerdown', (e) => {
    e.stopPropagation();
    trackDrag(
      e,
      (dx, dy) => {
        card.style.width = `${Math.max(MIN_CARD_WIDTH, chart.width + dx)}px`;
        card.style.height = `${Math.max(MIN_CARD_HEIGHT, chart.height + dy)}px`;
      },
      (dx, dy) => {
        const width = Math.max(MIN_CARD_WIDTH, Math.round(chart.width + dx));
        const height = Math.max(MIN_CARD_HEIGHT, Math.round(chart.height + dy));
        cb.onMutateChart(chart.id, (prev) => ({ ...prev, width, height }));
      },
    );
  });
}

function buildCard(layer: HTMLElement, chart: ChartSpec, cb: ChartsLayerCallbacks): HTMLDivElement {
  const card = document.createElement('div');
  card.className = `hop-sh-chart${cb.getSelectedChartId?.() === chart.id ? ' is-selected' : ''}`;
  card.dataset.chartId = chart.id;
  card.setAttribute('role', 'figure');
  card.setAttribute('aria-label', chart.title || chart.dataRange);
  card.style.left = `${chart.x}px`;
  card.style.top = `${chart.y}px`;
  card.style.width = `${chart.width}px`;
  card.style.height = `${chart.height}px`;

  const head = buildHead(chart, cb);
  const body = document.createElement('div');
  body.className = 'hop-sh-chart-body';
  paintBody(body, chart, cb);
  const resize = document.createElement('div');
  resize.className = 'hop-sh-chart-resize';

  bindMove(head, card, chart, cb);
  bindResize(resize, card, chart, cb);
  // Selecting must not re-render (that would break the drag in progress): flip the class directly.
  card.addEventListener('pointerdown', () => {
    for (const other of layer.querySelectorAll<HTMLElement>('.hop-sh-chart')) {
      other.classList.toggle('is-selected', other === card);
    }
    cb.onSelectChart?.(chart.id);
  });
  card.append(head, body, resize);
  return card;
}

export function renderChartsLayer(layer: HTMLElement, sheet: Worksheet, cb: ChartsLayerCallbacks): void {
  layer.replaceChildren();
  for (const chart of sheet.charts) layer.appendChild(buildCard(layer, chart, cb));
}
