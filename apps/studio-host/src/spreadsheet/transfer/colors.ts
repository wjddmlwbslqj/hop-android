/** Normalizes CSS colors produced by the sheet model to '#rrggbb' (undefined if unsupported). */
export function normalizeCssColor(input: string | undefined): string | undefined {
  if (!input) return undefined;
  const value = input.trim().toLowerCase();
  const short = /^#([0-9a-f]{3})$/.exec(value);
  if (short) return `#${[...short[1]].map((ch) => ch + ch).join('')}`;
  if (/^#[0-9a-f]{6}$/.test(value)) return value;
  const withAlpha = /^#([0-9a-f]{6})[0-9a-f]{2}$/.exec(value);
  if (withAlpha) return `#${withAlpha[1]}`;
  const fn = /^rgba?\(\s*(\d{1,3})\s*[, ]\s*(\d{1,3})\s*[, ]\s*(\d{1,3})\s*(?:[,/]\s*([\d.]+%?))?\s*\)$/.exec(value);
  if (!fn) return undefined;
  const alpha = parseAlpha(fn[4]);
  const channel = (raw: string) => {
    const n = Math.min(255, Number(raw));
    return Math.round(n * alpha + 255 * (1 - alpha));
  };
  return `#${[fn[1], fn[2], fn[3]].map((c) => channel(c).toString(16).padStart(2, '0')).join('')}`;
}

function parseAlpha(raw: string | undefined): number {
  if (raw === undefined) return 1;
  const n = raw.endsWith('%') ? Number.parseFloat(raw) / 100 : Number.parseFloat(raw);
  return Number.isFinite(n) ? Math.max(0, Math.min(1, n)) : 1;
}
