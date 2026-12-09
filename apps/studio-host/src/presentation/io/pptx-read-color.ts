/**
 * Theme colours and DrawingML colour elements for the PPTX reader (pure).
 *
 * Scheme colour names come from the file, so every lookup goes through a `Map` (a name such as `constructor` or
 * `__proto__` must never reach `Object.prototype`) and every value is validated as `RRGGBB` before it is used.
 */
import { CHART_PALETTE } from '../../charts/chart-palette';
import { attr, childElements, findDescendants, firstChild, parseXml, type XmlElement } from '../../core/docx/xml';

/** Scheme name (`accent1`, `tx1`, `bg2`, ...) -> `#RRGGBB`. */
export type SchemeColors = ReadonlyMap<string, string>;

export interface ResolvedColor {
  /** `#RRGGBB`, upper case. */
  hex: string;
  /** 0..1 when the colour is translucent; absent = opaque. */
  alpha?: number;
}

const THEME_KEYS = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'] as const;
const THEME_KEY_SET: ReadonlySet<string> = new Set(THEME_KEYS);
const MAPPED_KEYS = ['bg1', 'tx1', 'bg2', 'tx2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'] as const;
const DEFAULT_CLR_MAP: ReadonlyMap<string, string> = new Map([
  ['bg1', 'lt1'], ['tx1', 'dk1'], ['bg2', 'lt2'], ['tx2', 'dk2'],
  ...(['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'] as const).map((k) => [k, k] as [string, string]),
]);
const FALLBACK_THEME: ReadonlyMap<string, string> = new Map([
  ['dk1', '#0F172A'], ['lt1', '#FFFFFF'], ['dk2', '#334155'], ['lt2', '#F8FAFC'],
  ['accent1', CHART_PALETTE[0]], ['accent2', CHART_PALETTE[1]], ['accent3', CHART_PALETTE[2]],
  ['accent4', CHART_PALETTE[3]], ['accent5', CHART_PALETTE[4]], ['accent6', CHART_PALETTE[5]],
  ['hlink', '#0563C1'], ['folHlink', '#954F72'],
]);
const PRESET_COLORS: ReadonlyMap<string, string> = new Map([
  ['black', '000000'], ['white', 'FFFFFF'], ['red', 'FF0000'], ['green', '008000'], ['blue', '0000FF'],
  ['yellow', 'FFFF00'], ['gray', '808080'], ['grey', '808080'], ['orange', 'FFA500'],
]);
const SYSTEM_COLORS: ReadonlyMap<string, string> = new Map([['windowText', '000000'], ['window', 'FFFFFF']]);
const HEX6 = /^[0-9A-Fa-f]{6}$/;

/** Colours of a theme part (`a:clrScheme`), with the HOP defaults for every entry the file does not define. */
export function parseThemeColors(themeXml: string | undefined): Map<string, string> {
  const colors = new Map(FALLBACK_THEME);
  if (!themeXml) return colors;
  const scheme = findDescendants(parseXml(themeXml), 'clrScheme')[0];
  for (const child of childElements(scheme)) {
    if (!THEME_KEY_SET.has(child.local)) continue;
    const val = attr(firstChild(child, 'srgbClr'), 'val') ?? attr(firstChild(child, 'sysClr'), 'lastClr');
    if (val && HEX6.test(val)) colors.set(child.local, `#${val.toUpperCase()}`);
  }
  return colors;
}

/** `bg1 -> lt1`, `tx1 -> dk1`, ... from a `p:clrMap` / `a:overrideClrMapping`; unknown names and targets are ignored. */
export function readColorMap(node: XmlElement | null | undefined, base: ReadonlyMap<string, string> = DEFAULT_CLR_MAP): Map<string, string> {
  const map = new Map(base);
  if (!node) return map;
  for (const key of MAPPED_KEYS) {
    const target = attr(node, key);
    if (target && THEME_KEY_SET.has(target)) map.set(key, target);
  }
  return map;
}

/** Every name a `schemeClr` can carry: the theme keys themselves plus the mapped `bg1/tx1/bg2/tx2` (and accents). */
export function buildScheme(theme: ReadonlyMap<string, string>, clrMap: ReadonlyMap<string, string>): Map<string, string> {
  const scheme = new Map(theme);
  for (const [name, target] of clrMap) {
    const value = theme.get(target);
    if (value) scheme.set(name, value);
  }
  return scheme;
}

function rgb(hex: string): [number, number, number] {
  return [Number.parseInt(hex.slice(1, 3), 16), Number.parseInt(hex.slice(3, 5), 16), Number.parseInt(hex.slice(5, 7), 16)];
}

function toHex(channels: readonly number[]): string {
  return `#${channels.map((c) => Math.round(Math.min(255, Math.max(0, c))).toString(16).padStart(2, '0')).join('').toUpperCase()}`;
}

function hslOf([r, g, b]: [number, number, number]): [number, number, number] {
  const [rn, gn, bn] = [r / 255, g / 255, b / 255];
  const max = Math.max(rn, gn, bn);
  const min = Math.min(rn, gn, bn);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h = max === rn ? (gn - bn) / d + (gn < bn ? 6 : 0) : max === gn ? (bn - rn) / d + 2 : (rn - gn) / d + 4;
  h /= 6;
  return [h, s, l];
}

function channelOf(p: number, q: number, tIn: number): number {
  const t = tIn < 0 ? tIn + 1 : tIn > 1 ? tIn - 1 : tIn;
  if (t < 1 / 6) return p + (q - p) * 6 * t;
  if (t < 1 / 2) return q;
  if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
  return p;
}

function rgbOf([h, s, l]: [number, number, number]): [number, number, number] {
  if (s === 0) return [l * 255, l * 255, l * 255];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  return [channelOf(p, q, h + 1 / 3) * 255, channelOf(p, q, h) * 255, channelOf(p, q, h - 1 / 3) * 255];
}

function fraction(node: XmlElement): number | undefined {
  const n = Number(attr(node, 'val'));
  return Number.isFinite(n) ? n / 100000 : undefined;
}

/** `lumMod` / `lumOff` / `tint` / `shade` / `alpha` children of a colour element, applied in file order. */
function applyTransforms(base: string, colorNode: XmlElement): ResolvedColor {
  let channels = rgb(base);
  let alpha: number | undefined;
  for (const op of childElements(colorNode)) {
    const amount = fraction(op);
    if (amount === undefined) continue;
    if (op.local === 'alpha') alpha = Math.min(1, Math.max(0, amount));
    else if (op.local === 'lumMod' || op.local === 'lumOff') {
      const [h, s, l] = hslOf(channels as [number, number, number]);
      channels = rgbOf([h, s, Math.min(1, Math.max(0, op.local === 'lumMod' ? l * amount : l + amount))]);
    } else if (op.local === 'tint') channels = channels.map((c) => 255 - (255 - c) * amount) as [number, number, number];
    else if (op.local === 'shade') channels = channels.map((c) => c * amount) as [number, number, number];
  }
  return { hex: toHex(channels), ...(alpha !== undefined && alpha < 1 ? { alpha } : {}) };
}

function baseColor(color: XmlElement, scheme: SchemeColors, phClr: string | undefined): string | undefined {
  const val = attr(color, 'val');
  if (color.local === 'srgbClr') return val && HEX6.test(val) ? `#${val.toUpperCase()}` : undefined;
  if (color.local === 'schemeClr') return val === 'phClr' ? phClr : val ? scheme.get(val) : undefined;
  if (color.local === 'sysClr') {
    const last = attr(color, 'lastClr');
    const hex = last && HEX6.test(last) ? last : val ? SYSTEM_COLORS.get(val) : undefined;
    return hex ? `#${hex.toUpperCase()}` : undefined;
  }
  if (color.local === 'prstClr') {
    const hex = val ? PRESET_COLORS.get(val) : undefined;
    return hex ? `#${hex}` : undefined;
  }
  return undefined;
}

/**
 * The colour inside `node`: either a colour element itself (`a:srgbClr`, ...) or a container such as `a:solidFill`,
 * `a:fgClr` or `p:fillRef`. `phClr` is the colour a theme style placeholder (`phClr`) stands for.
 */
export function resolveColor(node: XmlElement | null | undefined, scheme: SchemeColors, phClr?: string): ResolvedColor | undefined {
  if (!node) return undefined;
  const direct = baseColor(node, scheme, phClr);
  if (direct) return applyTransforms(direct, node);
  for (const child of childElements(node)) {
    const base = baseColor(child, scheme, phClr);
    if (base) return applyTransforms(base, child);
  }
  return undefined;
}
