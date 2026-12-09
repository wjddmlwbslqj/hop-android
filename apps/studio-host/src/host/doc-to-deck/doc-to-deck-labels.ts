/**
 * Words of "Create slides from document": the one place that maps model values (notices, slide kinds,
 * hand-over outcomes) to translated text, so the model and the DOM code stay free of i18n.
 */
import { getLocale, t } from '../../hop-i18n';
import type { SlideTheme } from '../../presentation/model/themes';
import type { DeckNotice, DeckPreviewSlide, DocToDeckLabels } from './doc-to-deck-model';
import type { DocHeadingCounts } from './doc-to-deck-items';
import type { DeckHandOver } from './doc-to-deck-send';
import { handOverMessageKey } from './doc-to-deck-send';

export function deckLanguage(): 'ko' | 'en' {
  return getLocale() === 'ko' ? 'ko' : 'en';
}

export function docToDeckLabels(): DocToDeckLabels {
  return {
    intro: t('hop.docToDeck.introSlide'),
    chunkTitle: (n) => t('hop.docToDeck.chunkTitle', { n }),
    untitled: t('hop.docToDeck.untitled'),
  };
}

export function themeName(theme: Pick<SlideTheme, 'nameKo' | 'nameEn'>): string {
  return deckLanguage() === 'ko' ? theme.nameKo : theme.nameEn;
}

export function noticeText(notice: DeckNotice): string {
  switch (notice.code) {
    case 'no-headings':
      return t('hop.docToDeck.noHeadings');
    case 'level3-promoted':
      return t('hop.docToDeck.level3Promoted');
    case 'capped-paragraphs':
      return t('hop.docToDeck.cappedParagraphs', { scanned: notice.scanned, total: notice.total });
    case 'capped-chars':
      return t('hop.docToDeck.cappedChars');
    case 'capped-paragraph-text':
      return t('hop.docToDeck.cappedParagraphText');
    case 'truncated-slides':
      return t('hop.docToDeck.truncatedSlides', { max: notice.max });
  }
}

export function slideKindText(kind: DeckPreviewSlide['kind']): string {
  switch (kind) {
    case 'title':
      return t('hop.docToDeck.kindCover');
    case 'section':
      return t('hop.docToDeck.kindSection');
    case 'content':
      return t('hop.docToDeck.kindContent');
  }
}

export function headingStatsText(counts: DocHeadingCounts): string {
  return t('hop.docToDeck.headingStats', { h1: counts.h1, h2: counts.h2, h3: counts.h3, paragraphs: counts.paragraphs });
}

/** Toast text for a hand-over outcome. */
export function handOverText(outcome: DeckHandOver): string {
  const key = handOverMessageKey(outcome);
  return key === 'hop.docToDeck.done'
    ? t(key, { count: outcome.ok ? outcome.slideCount : 0 })
    : t(key);
}
