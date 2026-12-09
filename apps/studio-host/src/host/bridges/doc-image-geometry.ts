/** Pure sizing helpers for pictures that land in a document (HWPUNIT: 7200 per inch, 96 dpi px = 75 HU). */

export const HU_PER_PX = 75;
export const HU_PER_MM = 7200 / 25.4;

const DEFAULT_PAGE = {
  width: 59528,
  height: 84188,
  marginLeft: 8504,
  marginRight: 8504,
  marginTop: 5668,
  marginBottom: 4252,
};

export interface BodyArea {
  widthHu: number;
  heightHu: number;
}

function num(value: unknown, fallback: number): number {
  const n = typeof value === 'number' ? value : Number(value);
  return Number.isFinite(n) && n >= 0 ? n : fallback;
}

/** Text area of a section from a `getPageDef` result (object or JSON text). Falls back to A4 defaults. */
export function bodyAreaFromPageDef(pageDef: unknown): BodyArea {
  let def: Record<string, unknown> = {};
  if (typeof pageDef === 'string') {
    try {
      def = JSON.parse(pageDef) as Record<string, unknown>;
    } catch {
      def = {};
    }
  } else if (pageDef && typeof pageDef === 'object') {
    def = pageDef as Record<string, unknown>;
  }
  const width = num(def.width, DEFAULT_PAGE.width);
  const height = num(def.height, DEFAULT_PAGE.height);
  const horizontal = num(def.marginLeft, DEFAULT_PAGE.marginLeft) + num(def.marginRight, DEFAULT_PAGE.marginRight);
  const vertical = num(def.marginTop, DEFAULT_PAGE.marginTop) + num(def.marginBottom, DEFAULT_PAGE.marginBottom);
  return {
    widthHu: Math.max(6000, Math.round(width - horizontal)),
    heightHu: Math.max(6000, Math.round(height - vertical)),
  };
}

export function mmToHu(mm: number): number {
  return Math.round(mm * HU_PER_MM);
}

export interface FitLimits {
  body: BodyArea;
  /** extra cap on the width, e.g. a caller that wants a figure no wider than 148 mm */
  maxWidthHu?: number;
}

const MIN_SIDE_HU = 600;

/**
 * Natural size is px * 75 HU. The picture is only ever scaled DOWN: to the text width (or the caller's
 * narrower cap) and to the text height, so one picture always fits on a page.
 */
export function fitImageToBody(
  widthPx: number,
  heightPx: number,
  limits: FitLimits,
): { widthHu: number; heightHu: number } {
  const naturalW = Math.max(1, widthPx) * HU_PER_PX;
  const naturalH = Math.max(1, heightPx) * HU_PER_PX;
  const capW = Math.min(limits.body.widthHu, limits.maxWidthHu && limits.maxWidthHu > 0 ? limits.maxWidthHu : Infinity);
  const capH = limits.body.heightHu;
  const scale = Math.min(1, capW / naturalW, capH / naturalH);
  return {
    widthHu: Math.max(MIN_SIDE_HU, Math.round(naturalW * scale)),
    heightHu: Math.max(MIN_SIDE_HU, Math.round(naturalH * scale)),
  };
}

const PNG_SIGNATURE = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];

export function looksLikePng(bytes: Uint8Array): boolean {
  return bytes.length > 24 && PNG_SIGNATURE.every((b, i) => bytes[i] === b);
}

/** Pixel size from the IHDR chunk, or null for anything that is not a plausible PNG. */
export function pngDimensions(bytes: Uint8Array): { width: number; height: number } | null {
  if (!looksLikePng(bytes)) return null;
  const read = (offset: number) =>
    ((bytes[offset]! << 24) | (bytes[offset + 1]! << 16) | (bytes[offset + 2]! << 8) | bytes[offset + 3]!) >>> 0;
  const width = read(16);
  const height = read(20);
  const valid = (n: number) => n > 0 && n <= 65535;
  return valid(width) && valid(height) ? { width, height } : null;
}
