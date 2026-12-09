import { contrastRatio, ensureContrast, pickReadableTextColor } from './contrast';

/** Surface colors of the grid; `styles/sheet-view-modes.css` declares the dark one (a test pins them together). */
export const SHEET_DARK_SURFACE = '#2f343c';

/** Below this ratio a number-format color hint (e.g. red negatives) is replaced on a filled cell. */
const HINT_MIN_RATIO = 3;
const DARK_TEXT_MIN_RATIO = 4.5;
const DARK_BORDER_MIN_RATIO = 3;

export interface CellColorInput {
  /** Authored or conditional-format background. */
  bg?: string;
  /** Authored or conditional-format text color. */
  color?: string;
  /** Text color suggested by the number format (`[Red]`). Never overrides an authored color. */
  hint?: string;
  /** The grid sits on the dark surface (sheet dark mode or the global dark theme). */
  dark: boolean;
}

export interface CellColorResult {
  bg?: string;
  color?: string;
}

/**
 * Colors a cell is painted with. User-authored colors keep their meaning: a background is never
 * recolored and an authored text color is only lifted when the cell has no background and the dark
 * surface would swallow it. A cell with a background but no text color gets whichever ink reads
 * better on that background (otherwise it inherits the theme ink: light on light in a dark theme).
 */
export function resolveCellColors(input: CellColorInput): CellColorResult {
  const { bg, color, hint, dark } = input;
  if (bg) {
    if (color) return { bg, color };
    if (hint && (contrastRatio(hint, bg) ?? HINT_MIN_RATIO) >= HINT_MIN_RATIO) return { bg, color: hint };
    return { bg, color: pickReadableTextColor(bg) };
  }
  const text = color ?? hint;
  if (!text) return {};
  return { color: dark ? ensureContrast(text, SHEET_DARK_SURFACE, DARK_TEXT_MIN_RATIO) : text };
}

/** Border colors follow the same rule so default slate borders stay visible on the dark surface. */
export function resolveBorderColor(color: string | undefined, fallback: string, dark: boolean): string {
  const base = color ?? fallback;
  return dark ? ensureContrast(base, SHEET_DARK_SURFACE, DARK_BORDER_MIN_RATIO) : base;
}
