/**
 * Numeric helpers for sheet -> slide table import (pure): colours and the size layout.
 * Slide units are "slide pt" (rendered 1:1 as CSS px, see slide-model.ts).
 */

const MIN_COL_W = 36;
const MIN_ROW_H = 28;
const MAX_ROW_H = 72;
const MIN_SHRUNK_ROW_H = 22;
const DEFAULT_COL_W = 120;
const DEFAULT_ROW_H = 36;
/** A table that is narrower than this share of the box is widened to it (slide text is small). */
const MIN_WIDTH_SHARE = 0.55;

export interface TableBox { x: number; y: number; w: number; h: number }

const finite = (n: unknown): n is number => typeof n === 'number' && Number.isFinite(n);

/** '#rrggbb' (upper case) from #rgb / #rrggbb / #rrggbbaa / rgb() / rgba(); undefined for anything else, including 'none'. */
export function normalizeHex(input: string | undefined): string | undefined {
  if (!input) return undefined;
  const value = input.trim().toLowerCase();
  const short = /^#([0-9a-f]{3})$/.exec(value);
  if (short) return `#${[...short[1]].map((ch) => ch + ch).join('')}`.toUpperCase();
  const long = /^#([0-9a-f]{6})(?:[0-9a-f]{2})?$/.exec(value);
  if (long) return `#${long[1]}`.toUpperCase();
  const fn = /^rgba?\(\s*(\d{1,3})\s*[, ]\s*(\d{1,3})\s*[, ]\s*(\d{1,3})\s*(?:[,/]\s*[\d.]+%?)?\s*\)$/.exec(value);
  if (!fn) return undefined;
  return `#${[fn[1], fn[2], fn[3]].map((c) => Math.min(255, Number(c)).toString(16).padStart(2, '0')).join('')}`.toUpperCase();
}

function luminance(hex: string): number {
  const channel = (i: number): number => {
    const v = Number.parseInt(hex.slice(1 + i * 2, 3 + i * 2), 16) / 255;
    return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
  };
  return 0.2126 * channel(0) + 0.7152 * channel(1) + 0.0722 * channel(2);
}

export function contrastRatio(a: string, b: string): number {
  const [hi, lo] = [luminance(a), luminance(b)].sort((x, y) => y - x);
  return (hi + 0.05) / (lo + 0.05);
}

/** Black or white, whichever reads better on `background`. */
export function readableOn(background: string): string {
  return contrastRatio('#FFFFFF', background) >= contrastRatio('#000000', background) ? '#FFFFFF' : '#000000';
}

/** `color` when it is readable on `background` (contrast >= 2.5), else a readable black/white. */
export function ensureReadable(color: string, background: string): string {
  return contrastRatio(color, background) >= 2.5 ? color : readableOn(background);
}

export function looksNumeric(text: string): boolean {
  const t = text.trim();
  return t !== '' && /^[+\-(]?[₩$€£¥]?\s*[+\-]?\d[\d,.\s]*(?:[eE][+-]?\d+)?\s*[%)]?\s*(?:원|만원|억원|달러|배|명|건|개)?$/.test(t);
}

export interface LayoutInput {
  cols: number;
  rows: number;
  /** Preferred column widths (any unit, e.g. sheet px); missing/invalid entries fall back to the average. */
  naturalColW?: readonly number[];
  naturalRowH?: readonly number[];
  box: TableBox;
  /** 'fill': use exactly the box width (editing an existing table); 'natural': follow the natural widths, but between 55 % and 100 % of the box. */
  width: 'fill' | 'natural';
  align: 'left' | 'center';
}

export interface TableLayout { x: number; colWidths: number[]; rowHeights: number[]; w: number; h: number }

function splitWidths(weights: number[], total: number): number[] {
  const sum = weights.reduce((a, b) => a + b, 0) || weights.length;
  const raw = weights.map((w) => Math.max(MIN_COL_W, Math.round((w / sum) * total)));
  const excess = raw.reduce((a, b) => a + b, 0) - total;
  if (excess !== 0) {
    // Rounding / min-width drift goes to the widest column that can absorb it.
    const at = raw.indexOf(Math.max(...raw));
    raw[at] = Math.max(MIN_COL_W, raw[at] - excess);
  }
  return raw;
}

function rowHeights(input: LayoutInput, scaleX: number): number[] {
  const heights = Array.from({ length: input.rows }, (_v, r) => {
    const natural = input.naturalRowH?.[r];
    const base = finite(natural) && natural > 0 ? Math.round(natural * scaleX) : DEFAULT_ROW_H;
    return Math.max(MIN_ROW_H, Math.min(MAX_ROW_H, base));
  });
  const total = heights.reduce((a, b) => a + b, 0);
  if (!finite(input.box.h) || input.box.h <= 0 || total <= input.box.h) return heights;
  const k = input.box.h / total;
  return heights.map((h) => Math.max(MIN_SHRUNK_ROW_H, Math.floor(h * k)));
}

export function layoutTable(input: LayoutInput): TableLayout {
  const cols = Math.max(1, input.cols);
  const boxW = Math.max(cols * MIN_COL_W, finite(input.box.w) ? input.box.w : 0);
  const valid = (input.naturalColW ?? []).filter((w) => finite(w) && w > 0);
  const avg = valid.length > 0 ? valid.reduce((a, b) => a + b, 0) / valid.length : DEFAULT_COL_W;
  const weights = Array.from({ length: cols }, (_v, c) => {
    const w = input.naturalColW?.[c];
    return finite(w) && w > 0 ? w : avg;
  });
  const natural = weights.reduce((a, b) => a + b, 0);
  const hasNatural = valid.length > 0;
  const desired = hasNatural ? natural : cols * DEFAULT_COL_W;
  const target = input.width === 'fill' ? boxW : Math.round(Math.max(boxW * MIN_WIDTH_SHARE, Math.min(boxW, desired)));
  const colWidths = splitWidths(weights, Math.max(cols * MIN_COL_W, target));
  const w = colWidths.reduce((a, b) => a + b, 0);
  const heights = rowHeights(input, hasNatural && natural > 0 ? w / natural : 1);
  const x = input.align === 'center' ? Math.round(input.box.x + (boxW - w) / 2) : input.box.x;
  return { x, colWidths, rowHeights: heights, w, h: heights.reduce((a, b) => a + b, 0) };
}
