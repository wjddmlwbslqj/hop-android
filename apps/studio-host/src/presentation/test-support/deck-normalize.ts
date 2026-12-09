/**
 * Deck JSON in a comparable form (test support): ids dropped, z-order as a rank, and the values the model treats as
 * "absent" (false flags, default alignment / bullet / run formatting) written out, so two decks that mean the same compare equal.
 */
import { isCircularChartType, type PresentationDeck, type SlideElement, type TextParagraph } from '../model/slide-model';

type Json = Record<string, unknown>;

const DEFAULT_RUN = { fontSize: 16, fontFamily: '맑은 고딕', color: '#1E293B' };

function normalizeParagraphs(paragraphs: TextParagraph[]): Json[] {
  return paragraphs.map((p) => ({
    ...p,
    align: p.align ?? 'left',
    bullet: p.bullet ?? 'none',
    runs: p.runs.map((run) => ({
      ...DEFAULT_RUN,
      ...run,
      bold: Boolean(run.bold),
      italic: Boolean(run.italic),
      underline: Boolean(run.underline),
      strikethrough: Boolean(run.strikethrough),
    })),
  }));
}

function normalizeElement(el: SlideElement, rank: number): Json {
  const { id: _id, zIndex: _z, ...rest } = el as SlideElement & { id: string };
  const json: Json = { ...rest, zIndex: rank, locked: Boolean(el.locked) };
  if (el.kind === 'text' || el.kind === 'shape') json.paragraphs = normalizeParagraphs(el.paragraphs);
  if (el.kind === 'shape') json.shadow = Boolean(el.shadow);
  if (el.kind === 'table') {
    json.headerRow = el.headerRow !== false;
    json.stripedRows = el.stripedRows !== false;
  }
  if (el.kind === 'chart' && isCircularChartType(el.chartType)) {
    // the HOP renderer colours slices from the palette and the file stores per-slice colours: the series colour is not data
    json.series = el.series.slice(0, 1).map((series) => ({ ...series, color: '' }));
  }
  return json;
}

export function normalizeDeck(deck: PresentationDeck): Json {
  const { activeSlideIndex: _active, ...rest } = deck;
  return {
    ...rest,
    slides: deck.slides.map(({ id: _id, ...slide }) => ({
      ...slide,
      elements: [...slide.elements]
        .sort((a, b) => a.zIndex - b.zIndex)
        .map((el, rank) => normalizeElement(el, rank + 1)),
    })),
  };
}
