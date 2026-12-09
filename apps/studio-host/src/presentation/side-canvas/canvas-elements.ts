import { getLocale } from '../../hop-i18n';
/**
 * Element factories and placement of the document side canvas (PURE). Everything is built from the regular slide
 * model so the slide canvas, the rasterizer and the carrier codec need no special cases.
 */
import { chartSpecToSlideFields, type ChartSpec } from '../../charts/chart-spec';
import { nextElementZIndex } from '../model/slide-edit-ops';
import {
  createChartElement,
  createImageElement,
  createShapeElement,
  createTextElement,
  type ChartElement,
  type ImageElement,
  type PresentationDeck,
  type ShapeElement,
  type ShapePreset,
  type Slide,
  type SlideElement,
  type TextElement,
} from '../model/slide-model';
import { getSlideTheme } from '../model/themes';
import { canvasSizeOf, canvasSlide } from './canvas-deck';
import { keepReachable } from './canvas-geometry';
import type { CanvasSize } from './canvas-presets';

/** Diagram palette: readable on white paper and in print. */
export const DIAGRAM_COLORS = {
  fill: '#2563EB',
  stroke: '#1E40AF',
  onFill: '#FFFFFF',
  ink: '#1E293B',
  line: '#334155',
} as const;

/** Shapes offered by the picker, in display order (the slide shape catalog). */
export const DIAGRAM_SHAPES: readonly ShapePreset[] = [
  'rect', 'roundRect', 'ellipse', 'diamond', 'triangle', 'star5', 'callout',
  'rightArrow', 'leftArrow', 'upArrow', 'downArrow', 'arrowLine', 'line',
];

export function isLinePreset(preset: ShapePreset): boolean {
  return preset === 'line' || preset === 'arrowLine';
}

function clamp(value: number, min: number, max: number): number {
  return Math.min(max, Math.max(min, value));
}

/** Default box of a new shape, proportional to the canvas so it looks right on every ratio. */
export function defaultShapeBox(preset: ShapePreset, canvas: CanvasSize): { w: number; h: number } {
  const base = clamp(Math.round(Math.min(canvas.w * 0.26, canvas.h * 0.42)), 64, 200);
  if (isLinePreset(preset)) return { w: clamp(Math.round(canvas.w * 0.28), 80, 240), h: 32 };
  if (preset === 'rightArrow' || preset === 'leftArrow') return { w: Math.round(base * 1.2), h: Math.round(base * 0.7) };
  if (preset === 'upArrow' || preset === 'downArrow') return { w: Math.round(base * 0.7), h: Math.round(base * 1.2) };
  if (preset === 'triangle' || preset === 'star5' || preset === 'diamond') return { w: base, h: Math.round(base * 0.9) };
  if (preset === 'callout') return { w: Math.round(base * 1.3), h: Math.round(base * 0.85) };
  return { w: Math.round(base * 1.3), h: Math.round(base * 0.75) };
}

export function newShape(preset: ShapePreset, canvas: CanvasSize, name?: string): ShapeElement {
  const box = defaultShapeBox(preset, canvas);
  const theme = getSlideTheme('clean');
  const line = isLinePreset(preset);
  return createShapeElement(preset, theme, {
    ...box,
    ...(name ? { name } : {}),
    fill: line ? 'none' : DIAGRAM_COLORS.fill,
    stroke: line ? DIAGRAM_COLORS.line : DIAGRAM_COLORS.stroke,
    strokeWidth: line ? 3 : 1.5,
  });
}

/** Text box with one editable line. The caller supplies the (translated) placeholder text and name. */
export function newTextBox(canvas: CanvasSize, text: string, name?: string): TextElement {
  const w = clamp(Math.round(canvas.w * 0.4), 120, 320);
  return createTextElement({
    text,
    fontSize: 18,
    color: DIAGRAM_COLORS.ink,
    w,
    h: 44,
    verticalAlign: 'middle',
    ...(name ? { name } : {}),
  });
}

/** Picture at its natural proportions, at most 60% of the canvas width / 80% of its height, never enlarged. */
export function newPicture(
  dataUrl: string,
  mime: string,
  natural: { width: number; height: number },
  canvas: CanvasSize,
  options: { name?: string; alt?: string } = {},
): ImageElement {
  const nw = Math.max(1, natural.width);
  const nh = Math.max(1, natural.height);
  const scale = Math.min(1, (canvas.w * 0.6) / nw, (canvas.h * 0.8) / nh);
  return createImageElement(dataUrl, mime, {
    w: Math.max(16, Math.round(nw * scale)),
    h: Math.max(12, Math.round(nh * scale)),
    ...(options.name ? { name: options.name } : {}),
    ...(options.alt ? { alt: options.alt } : {}),
  });
}

/** The chart box inside the canvas: wide enough to read, at most 85% of the height. */
export function defaultChartBox(canvas: CanvasSize): { w: number; h: number } {
  const w = clamp(Math.round(canvas.w * 0.78), 160, 460);
  const h = clamp(Math.round(w * 0.62), 100, Math.round(canvas.h * 0.85));
  return { w, h };
}

/** Slide chart element from a neutral spec. Kinds without a slide equivalent degrade (area -> line, doughnut -> pie). */
export function newChart(spec: ChartSpec, canvas: CanvasSize, name?: string): ChartElement {
  const fields = chartSpecToSlideFields(spec);
  return createChartElement(fields.chartType, getSlideTheme('clean'), getLocale(), {
    ...defaultChartBox(canvas),
    title: fields.title,
    categories: fields.categories,
    series: fields.series,
    showLegend: fields.showLegend,
    ...(name ? { name } : {}),
  });
}

/** Updates an existing chart element from edited data, keeping its box, rotation and stacking. */
export function applyChartSpec(el: ChartElement, spec: ChartSpec): void {
  const fields = chartSpecToSlideFields(spec);
  el.chartType = fields.chartType;
  el.title = fields.title;
  el.categories = fields.categories;
  el.series = fields.series;
  el.showLegend = fields.showLegend;
}

/** Where the n-th element goes: centered, shifted diagonally so successive additions do not hide each other. */
export function cascadePosition(canvas: CanvasSize, box: { w: number; h: number }, index: number): { x: number; y: number } {
  const step = (index % 8) * 14;
  return {
    x: Math.round((canvas.w - box.w) / 2 + step - 49),
    y: Math.round((canvas.h - box.h) / 2 + step - 49),
  };
}

/** Adds `el` on top of the canvas, positioned by `cascadePosition` (unless it already has a placement). */
export function placeOnCanvas(deck: PresentationDeck, el: SlideElement, options: { place?: boolean } = {}): SlideElement {
  const slide: Slide = canvasSlide(deck);
  const canvas = canvasSizeOf(deck);
  if (options.place !== false) {
    const pos = cascadePosition(canvas, el, slide.elements.length);
    el.x = pos.x;
    el.y = pos.y;
  }
  el.zIndex = nextElementZIndex(slide);
  keepReachable(el, canvas);
  slide.elements.push(el);
  return el;
}

/** Removes an element; true when something was removed. */
export function removeElement(deck: PresentationDeck, id: string): boolean {
  const slide = canvasSlide(deck);
  const before = slide.elements.length;
  slide.elements = slide.elements.filter((el) => el.id !== id);
  return slide.elements.length !== before;
}

export function findElement(deck: PresentationDeck, id: string | null): SlideElement | null {
  if (!id) return null;
  return canvasSlide(deck).elements.find((el) => el.id === id) ?? null;
}

/** Moves an element by whole pixels (arrow keys); returns true when it moved. */
export function nudgeElement(deck: PresentationDeck, id: string, dx: number, dy: number): boolean {
  const el = findElement(deck, id);
  if (!el || el.locked || (dx === 0 && dy === 0)) return false;
  el.x = Math.round(el.x + dx);
  el.y = Math.round(el.y + dy);
  keepReachable(el, canvasSizeOf(deck));
  return true;
}
