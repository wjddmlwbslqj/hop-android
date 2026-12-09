import { normalizeCssColor } from '../transfer/colors';

/**
 * WCAG contrast helpers for sheet colors. Pure: colors in, colors out. Unparsable input (named
 * colors, `var(...)`) is never rewritten by the helpers that adjust colors, so a value the model
 * cannot reason about stays exactly as authored.
 */
export interface Rgb {
  r: number;
  g: number;
  b: number;
}

/** Ink colors chosen for cells that only carry a background. */
export const INK_DARK = '#0f172a';
export const INK_LIGHT = '#ffffff';

export function parseColor(input: string | undefined): Rgb | null {
  const hex = normalizeCssColor(input);
  if (!hex) return null;
  return { r: Number.parseInt(hex.slice(1, 3), 16), g: Number.parseInt(hex.slice(3, 5), 16), b: Number.parseInt(hex.slice(5, 7), 16) };
}

export function toHex(rgb: Rgb): string {
  const part = (value: number) => Math.max(0, Math.min(255, Math.round(value))).toString(16).padStart(2, '0');
  return `#${part(rgb.r)}${part(rgb.g)}${part(rgb.b)}`;
}

function linear(channel: number): number {
  const c = channel / 255;
  return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
}

/** WCAG relative luminance, 0 (black) .. 1 (white). */
export function relativeLuminance(rgb: Rgb): number {
  return 0.2126 * linear(rgb.r) + 0.7152 * linear(rgb.g) + 0.0722 * linear(rgb.b);
}

function ratioOf(a: Rgb, b: Rgb): number {
  const la = relativeLuminance(a);
  const lb = relativeLuminance(b);
  return (Math.max(la, lb) + 0.05) / (Math.min(la, lb) + 0.05);
}

/** WCAG contrast ratio (1..21), or null when either color cannot be parsed. */
export function contrastRatio(a: string, b: string): number | null {
  const ca = parseColor(a);
  const cb = parseColor(b);
  return ca && cb ? ratioOf(ca, cb) : null;
}

/**
 * The ink (dark or light) that reads better on `bg`. An unparsable background gets the dark ink,
 * which is what the light theme uses anyway.
 */
export function pickReadableTextColor(bg: string | undefined, ink: { dark?: string; light?: string } = {}): string {
  const dark = ink.dark ?? INK_DARK;
  const light = ink.light ?? INK_LIGHT;
  const back = parseColor(bg);
  const darkRgb = parseColor(dark);
  const lightRgb = parseColor(light);
  if (!back || !darkRgb || !lightRgb) return dark;
  return ratioOf(darkRgb, back) >= ratioOf(lightRgb, back) ? dark : light;
}

function mix(from: Rgb, to: Rgb, amount: number): Rgb {
  return {
    r: from.r + (to.r - from.r) * amount,
    g: from.g + (to.g - from.g) * amount,
    b: from.b + (to.b - from.b) * amount,
  };
}

/**
 * Keeps `color` when it already reads on `surface`; otherwise moves it toward white (dark surface)
 * or black (light surface) by the smallest amount that reaches `minRatio`. The hue survives, so a
 * red stays a red. Unparsable input is returned unchanged.
 */
export function ensureContrast(color: string, surface: string, minRatio = 4.5): string {
  const fg = parseColor(color);
  const back = parseColor(surface);
  if (!fg || !back) return color;
  if (ratioOf(fg, back) >= minRatio) return color;
  const target: Rgb = relativeLuminance(back) < 0.5 ? { r: 255, g: 255, b: 255 } : { r: 0, g: 0, b: 0 };
  const rounded = (amount: number): Rgb => parseColor(toHex(mix(fg, target, amount))) ?? target;
  let low = 0;
  let high = 1;
  for (let i = 0; i < 12; i += 1) {
    const middle = (low + high) / 2;
    if (ratioOf(rounded(middle), back) >= minRatio) high = middle;
    else low = middle;
  }
  return toHex(rounded(high));
}
