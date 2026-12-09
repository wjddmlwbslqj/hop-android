import { describe, expect, it } from 'vitest';
import { CHART_PALETTE } from '../../charts/chart-palette';
import { TABLE_HEADER_STYLE } from '../../core/hop-brand-colors';
import { contrastRatio } from '../../spreadsheet/engine/contrast';
import { themeChartPalette } from './slide-sheet-link';
import { getSlideTheme, SLIDE_THEMES } from './themes';

describe('slide themes', () => {
  it('ids are unique and an unknown id falls back to the default theme', () => {
    const ids = SLIDE_THEMES.map((t) => t.id);
    expect(new Set(ids).size).toBe(ids.length);
    expect(getSlideTheme('does-not-exist')).toBe(SLIDE_THEMES[0]);
    expect(getSlideTheme(undefined)).toBe(SLIDE_THEMES[0]);
  });

  it('the default "HOP Classic" theme keeps its persisted id and carries the shared HOP palette and table header', () => {
    const classic = SLIDE_THEMES[0];
    expect(classic.id).toBe('clean');
    expect([classic.nameKo, classic.nameEn]).toEqual(['HOP 클래식', 'HOP Classic']);
    expect([classic.accent1, classic.accent2, classic.accent3]).toEqual(CHART_PALETTE.slice(0, 3));
    expect([classic.tableHeaderBg, classic.tableHeaderText]).toEqual([TABLE_HEADER_STYLE.bg, TABLE_HEADER_STYLE.text]);
    expect(themeChartPalette(classic)).toEqual([...CHART_PALETTE]);
  });

  it('every theme offers six chart colours: its own three accents, then the shared tail', () => {
    for (const theme of SLIDE_THEMES) {
      const palette = themeChartPalette(theme);
      expect(palette, theme.id).toHaveLength(6);
      expect(palette.slice(3), theme.id).toEqual(CHART_PALETTE.slice(3));
    }
  });

  it('text reads on every theme surface (>= 4.5:1)', () => {
    for (const theme of SLIDE_THEMES) {
      const pairs: Array<[string, string, string]> = [
        ['title on page', theme.titleColor, theme.bg],
        ['body on page', theme.bodyColor, theme.bg],
        ['body on surface', theme.bodyColor, theme.surface],
        ['table header', theme.tableHeaderText, theme.tableHeaderBg],
        ['body on stripe', theme.bodyColor, theme.tableStripeBg],
      ];
      for (const [label, fg, bg] of pairs) {
        expect(contrastRatio(fg, bg), `${theme.id}: ${label} (${fg} on ${bg})`).toBeGreaterThanOrEqual(4.5);
      }
    }
  });
});
