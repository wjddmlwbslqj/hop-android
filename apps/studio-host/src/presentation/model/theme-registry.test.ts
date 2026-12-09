import { describe, expect, it } from 'vitest';
import { DESIGN_THEMES } from '../../host/deckcraft/deckcraft-themes';
import { SLIDE_THEMES } from './themes';

// cq-16: a theme name shown in the document and in the slides means ONE palette.
describe('theme registry', () => {
  it('every document design theme named like a slide theme has the slide palette and fonts', () => {
    const shared = DESIGN_THEMES.filter((d) => SLIDE_THEMES.some((s) => s.nameEn === d.nameEn || s.nameKo === d.nameKo));
    expect(shared.map((d) => d.id).sort()).toEqual(['executive-navy', 'hop-classic']);
    for (const design of shared) {
      const slide = SLIDE_THEMES.find((s) => s.nameEn === design.nameEn || s.nameKo === design.nameKo)!;
      expect(design.nameEn, design.id).toBe(slide.nameEn);
      expect(design.nameKo, design.id).toBe(slide.nameKo);
      expect(design.accent, design.id).toBe(slide.accent1);
      expect(design.accent2, design.id).toBe(slide.accent2);
      expect(design.textColor, design.id).toBe(slide.bodyColor);
      expect(design.surfaceTint, design.id).toBe(slide.bg);
      expect([design.headingFont, design.bodyFont], design.id).toEqual([slide.headingFont, slide.bodyFont]);
    }
  });
});
