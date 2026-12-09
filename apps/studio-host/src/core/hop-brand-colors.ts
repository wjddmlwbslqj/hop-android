/**
 * HOP-owned colour constants for CONTENT defaults (what ends up inside documents, sheets and slides).
 *
 * Leaf module, no imports. `styles/hop-tokens.css` carries the same accents for the UI chrome
 * (`--hop-doc-accent`, `--hop-sheet-accent`, `--hop-slide-accent`) and `--hop-table-header-*`; the
 * test `hop-tokens.test.ts` keeps CSS and TypeScript identical.
 */

/** Per-app accent (light theme), usable as text on white and as a fill under white text (>= 4.5:1 both ways). */
export const HOP_APP_ACCENT = Object.freeze({
  document: '#2457C6',
  sheet: '#0A7355',
  slide: '#B5380C',
} as const);

/**
 * The ONE table header look of HOP-authored tables: the sheet table builder (Hangul / Word documents),
 * the side sheet, the default slide theme and the sample workbooks. Soft tint + dark ink so printed
 * documents stay light; contrast of text on background is 9:1 or better.
 */
export const TABLE_HEADER_STYLE = Object.freeze({
  bg: '#E3ECFB',
  text: '#14306E',
} as const);
