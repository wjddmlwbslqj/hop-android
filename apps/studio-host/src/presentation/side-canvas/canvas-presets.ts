/**
 * Canvas size presets of the document side canvas (PURE).
 *
 * Sizes are CSS px (1 px = 75 HWPUNIT in a document), chosen so a 16 px label comes out near body-text size once the
 * picture is scaled to the page text width. Only the ratio is a public promise; the pixel size may be refined later.
 */
export type CanvasRatioId = 'banner' | 'wide' | 'standard' | 'square';

export interface CanvasSize {
  w: number;
  h: number;
}

export interface CanvasPreset extends CanvasSize {
  id: CanvasRatioId;
  /** Short label stored in the picture carrier (`GraphicSpec.canvas.ratio`). */
  ratio: string;
}

export const CANVAS_PRESETS: readonly CanvasPreset[] = [
  { id: 'banner', ratio: '3:1', w: 660, h: 220 },
  { id: 'wide', ratio: '16:9', w: 640, h: 360 },
  { id: 'standard', ratio: '4:3', w: 560, h: 420 },
  { id: 'square', ratio: '1:1', w: 460, h: 460 },
];

export const DEFAULT_RATIO_ID: CanvasRatioId = 'wide';

/** Hostile or future specs are clamped into this range so the canvas always fits a pane and a raster budget. */
export const MIN_CANVAS_UNIT = 120;
export const MAX_CANVAS_UNIT = 1600;

export function presetById(id: CanvasRatioId): CanvasPreset {
  return CANVAS_PRESETS.find((preset) => preset.id === id) ?? CANVAS_PRESETS[1];
}

export function isRatioId(value: unknown): value is CanvasRatioId {
  return CANVAS_PRESETS.some((preset) => preset.id === value);
}

export function clampCanvasUnit(value: unknown, fallback: number): number {
  const n = typeof value === 'number' && Number.isFinite(value) ? Math.round(value) : fallback;
  return Math.min(MAX_CANVAS_UNIT, Math.max(MIN_CANVAS_UNIT, n));
}

export function clampCanvasSize(size: Partial<CanvasSize> | null | undefined): CanvasSize {
  const fallback = presetById(DEFAULT_RATIO_ID);
  return { w: clampCanvasUnit(size?.w, fallback.w), h: clampCanvasUnit(size?.h, fallback.h) };
}

/** Which preset a stored canvas belongs to, or `'custom'` when label and shape do not agree. */
export function ratioIdForCanvas(canvas: { w: number; h: number; ratio: string }): CanvasRatioId | 'custom' {
  const preset = CANVAS_PRESETS.find((item) => item.ratio === canvas.ratio);
  if (!preset) return 'custom';
  const aspect = canvas.w / canvas.h;
  const expected = preset.w / preset.h;
  return Math.abs(aspect - expected) / expected < 0.03 ? preset.id : 'custom';
}

/** Preset whose shape the size has (within 3%), else 'custom'. */
export function ratioIdForSize(size: CanvasSize): CanvasRatioId | 'custom' {
  const aspect = size.w / size.h;
  const hit = CANVAS_PRESETS.find((item) => Math.abs(aspect - item.w / item.h) / (item.w / item.h) < 0.03);
  return hit ? hit.id : 'custom';
}

/** Label written into the carrier (`GraphicSpec.canvas.ratio`); matches the codec's `[A-Za-z0-9:._-]{1,16}` pattern. */
export function ratioLabelFor(id: CanvasRatioId | 'custom'): string {
  return id === 'custom' ? 'custom' : presetById(id).ratio;
}

/** Largest box of the given aspect that fits inside `box` (never enlarged beyond `maxScale`). */
export function fitSizeIntoBox(size: CanvasSize, box: CanvasSize, maxScale = 1): CanvasSize & { scale: number } {
  if (size.w <= 0 || size.h <= 0 || box.w <= 0 || box.h <= 0) return { w: 0, h: 0, scale: 0 };
  const scale = Math.min(box.w / size.w, box.h / size.h, maxScale);
  return { w: Math.round(size.w * scale), h: Math.round(size.h * scale), scale };
}
