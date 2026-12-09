/**
 * ONE theme registry for HOP (cq-16): a theme name means one palette everywhere. The document design themes
 * (`host/deckcraft/deckcraft-themes.ts`) that share a display name with a slide theme take their colours and fonts
 * from the slide theme here instead of keeping a second, drifting copy.
 */
import { getSlideTheme, type SlideThemeId } from './themes';

/** The fields of a document design theme that a slide theme defines. */
export interface SharedThemePalette {
  nameKo: string;
  nameEn: string;
  headingFont: string;
  bodyFont: string;
  accent: string;
  accent2: string;
  textColor: string;
  surfaceTint: string;
}

export function sharedThemePalette(id: SlideThemeId): SharedThemePalette {
  const theme = getSlideTheme(id);
  return {
    nameKo: theme.nameKo,
    nameEn: theme.nameEn,
    headingFont: theme.headingFont,
    bodyFont: theme.bodyFont,
    accent: theme.accent1,
    accent2: theme.accent2,
    textColor: theme.bodyColor,
    surfaceTint: theme.bg,
  };
}
