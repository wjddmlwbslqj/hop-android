/**
 * What the read-aloud player says for one slide (pure): the spoken labels (translator injected) plus
 * `buildSlideSpeechSegments`. Kept apart from the session so both can be tested without a DOM or an i18n catalog.
 */
import type { PresentationDeck } from './slide-model';
import { buildSlideSpeechSegments, type SlideSpeechLabels, type SpeechSegment } from './slide-speech';

export type SpeechTranslate = (key: string, params?: Record<string, string | number>) => string;

export function buildSpeechLabels(tr: SpeechTranslate): SlideSpeechLabels {
  return {
    notes: tr('hop.slideSpeech.labelNotes'),
    table: tr('hop.slideSpeech.labelTable'),
    chart: tr('hop.slideSpeech.labelChart'),
    image: tr('hop.slideSpeech.labelImage'),
    row: (n) => tr('hop.slideSpeech.labelRow', { n }),
    slide: (index, total) => tr('hop.slideSpeech.labelSlide', { index, total }),
  };
}

export interface CollectSpeechOptions {
  includeNotes: boolean;
  tr: SpeechTranslate;
}

/** True when the slide has something to read besides the "Slide N of M" label. */
export function hasReadableContent(segments: readonly SpeechSegment[]): boolean {
  return segments.some((s) => s.part !== 'label');
}

/**
 * Segments of `deck.slides[slideIndex]` (starting with the "Slide N of M" label); empty for an unknown index and for
 * a slide that has nothing to read, so the player can say so instead of announcing a blank slide.
 */
export function collectSlideSegments(deck: PresentationDeck, slideIndex: number, o: CollectSpeechOptions): SpeechSegment[] {
  const slide = deck.slides[slideIndex];
  if (!slide) return [];
  const segments = buildSlideSpeechSegments(slide, {
    includeNotes: o.includeNotes,
    labels: buildSpeechLabels(o.tr),
    slideNumber: { index1: slideIndex + 1, total: deck.slides.length },
  });
  return hasReadableContent(segments) ? segments : [];
}
