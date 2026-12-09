/**
 * Style edits of the selected canvas element (PURE). The caller takes the history snapshot first; every function
 * returns whether it changed anything so the caller can skip empty undo steps.
 */
import { isSafeColor } from '../../charts/svg-util';
import type { SlideElement } from '../model/slide-model';

export const MIN_FONT_SIZE = 8;
export const MAX_FONT_SIZE = 96;
export const MIN_STROKE_WIDTH = 0;
export const MAX_STROKE_WIDTH = 24;

type TextualElement = Extract<SlideElement, { kind: 'text' | 'shape' }>;

export function isTextual(el: SlideElement | null | undefined): el is TextualElement {
  return el?.kind === 'text' || el?.kind === 'shape';
}

/** `none` is allowed for fill/outline; anything else must pass the conservative color whitelist. */
export function isUsableColor(value: unknown): value is string {
  return value === 'none' || isSafeColor(value);
}

export function setFill(el: SlideElement, color: string): boolean {
  if (!isUsableColor(color)) return false;
  if (el.kind === 'shape') {
    if (el.fill === color && !el.fillGradient) return false;
    el.fill = color;
    delete el.fillGradient;
    return true;
  }
  if (el.kind === 'text') {
    const next = color === 'none' ? undefined : color;
    if (el.fill === next) return false;
    if (next === undefined) delete el.fill;
    else el.fill = next;
    return true;
  }
  return false;
}

export function setOutline(el: SlideElement, color: string): boolean {
  if (!isUsableColor(color)) return false;
  if (el.kind === 'shape') {
    if (el.stroke === color) return false;
    el.stroke = color;
    if (color !== 'none' && el.strokeWidth <= 0) el.strokeWidth = 1.5;
    return true;
  }
  if (el.kind === 'text' || el.kind === 'image') {
    if (el.stroke === color) return false;
    if (color === 'none') {
      delete el.stroke;
      delete el.strokeWidth;
    } else {
      el.stroke = color;
      if (!el.strokeWidth || el.strokeWidth <= 0) el.strokeWidth = 1.5;
    }
    return true;
  }
  return false;
}

export function setStrokeWidth(el: SlideElement, width: number): boolean {
  if (!Number.isFinite(width)) return false;
  const next = Math.min(MAX_STROKE_WIDTH, Math.max(MIN_STROKE_WIDTH, Math.round(width * 2) / 2));
  if (el.kind !== 'shape' && el.kind !== 'text' && el.kind !== 'image') return false;
  if (el.strokeWidth === next) return false;
  el.strokeWidth = next;
  return true;
}

export function setTextColor(el: SlideElement, color: string): boolean {
  if (!isTextual(el) || !isSafeColor(color)) return false;
  let changed = false;
  for (const paragraph of el.paragraphs) {
    for (const run of paragraph.runs) {
      if (run.color !== color) {
        run.color = color;
        changed = true;
      }
    }
  }
  return changed;
}

/** Adds `delta` px to every run (clamped); an empty element has nothing to resize. */
export function changeFontSize(el: SlideElement, delta: number): boolean {
  if (!isTextual(el) || !Number.isFinite(delta) || delta === 0) return false;
  let changed = false;
  for (const paragraph of el.paragraphs) {
    for (const run of paragraph.runs) {
      const next = Math.min(MAX_FONT_SIZE, Math.max(MIN_FONT_SIZE, (run.fontSize ?? 18) + delta));
      if (next !== run.fontSize) {
        run.fontSize = next;
        changed = true;
      }
    }
  }
  return changed;
}

/** Bold on/off by the first run (like the slide ribbon): all runs follow it. */
export function toggleBold(el: SlideElement): boolean {
  if (!isTextual(el)) return false;
  const first = el.paragraphs[0]?.runs[0];
  if (!first) return false;
  const next = !first.bold;
  for (const paragraph of el.paragraphs) for (const run of paragraph.runs) run.bold = next;
  return true;
}

export function setOpacity(el: SlideElement, opacity: number): boolean {
  if (!Number.isFinite(opacity)) return false;
  const next = Math.min(1, Math.max(0.1, Math.round(opacity * 100) / 100));
  if (el.opacity === next) return false;
  el.opacity = next;
  return true;
}

/** Current value shown by the inspector: first run's size, bold, color. */
export function readTextStyle(el: SlideElement | null): { fontSize: number; bold: boolean; color: string } | null {
  if (!isTextual(el)) return null;
  const run = el.paragraphs[0]?.runs[0];
  return {
    fontSize: run?.fontSize ?? 18,
    bold: Boolean(run?.bold),
    color: run?.color && isSafeColor(run.color) ? run.color : el.kind === 'shape' ? '#FFFFFF' : '#1E293B',
  };
}
