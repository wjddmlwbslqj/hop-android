/**
 * The ONE default chart palette of HOP (slides, sheets, documents, PPTX/XLSX theme accents).
 *
 * Leaf module on purpose: no imports, so the chart model, the OOXML codecs and the spreadsheet engine
 * can all depend on it. `styles/hop-tokens.css` mirrors the list as `--hop-chart-1..6`; a unit test
 * keeps both in sync. Every colour keeps at least 3:1 against white (graphics contrast, WCAG 1.4.11)
 * because chart frames are always painted on white, also in dark mode.
 *
 * Order matters: series 1 and 2 are the pair that survives every kind of colour-vision deficiency
 * (blue / amber), the rest follow with alternating hue families.
 */
export const CHART_PALETTE: readonly string[] = Object.freeze(['#2563EB', '#D97706', '#059669', '#7C3AED', '#DB2777', '#0891B2']);

/** Palette colour for series / slice `index` (wraps; negative or fractional indexes are tolerated). */
export function chartPaletteColor(index: number): string {
  const n = CHART_PALETTE.length;
  const i = Number.isFinite(index) ? Math.trunc(index) : 0;
  return CHART_PALETTE[((i % n) + n) % n];
}
