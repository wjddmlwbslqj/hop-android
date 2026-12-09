/**
 * View model of the statistics popup (pure): turns `DeckStats` into labelled, pre-formatted rows. The numbers are
 * never recomputed here - every value comes from `computeDeckStats` - so the popup and the controller always agree.
 * The translator and the locale are parameters; no DOM, no i18n import.
 */
import { formatMmSs, type DeckStats, type ObjectCounts, type SlideStats, type TextCounts } from './slide-stats';
import { pluralKey } from '../../hop-i18n/plural';

export type StatsTranslate = (key: string, params?: Record<string, string | number>) => string;

export interface StatsRow {
  key: string;
  label: string;
  value: string;
}

export interface StatsTextRow {
  key: 'title' | 'body' | 'notes' | 'total';
  label: string;
  words: string;
  chars: string;
  charsNoSpaces: string;
}

export type StatsSlideFlag = 'noTitle' | 'noNotes' | 'empty';

export interface StatsSlideRow {
  slideId: string;
  index1: number;
  /** Visible title or the "(untitled)" label. */
  title: string;
  untitled: boolean;
  objects: string;
  words: string;
  notesChars: string;
  talk: string;
  flags: StatsSlideFlag[];
  /** Plain-language flag labels, same order as `flags` (shown as text, never colour alone). */
  flagLabels: string[];
}

export interface StatsViewModel {
  overview: StatsRow[];
  objects: StatsRow[];
  text: StatsTextRow[];
  slides: StatsSlideRow[];
  /** One-line summary for the status bar, e.g. "12 slides · ~08:30". */
  summary: string;
}

/** `Intl.NumberFormat` that never throws on an unknown locale tag. */
export function createCountFormatter(locale: string): (n: number) => string {
  let formatter: Intl.NumberFormat;
  try {
    formatter = new Intl.NumberFormat(locale);
  } catch {
    formatter = new Intl.NumberFormat('en');
  }
  return (n) => formatter.format(Number.isFinite(n) ? n : 0);
}

const OBJECT_ROWS: ReadonlyArray<readonly [keyof ObjectCounts, string]> = [
  ['total', 'hop.slideStats.objectsTotal'],
  ['text', 'hop.slideStats.objText'],
  ['shape', 'hop.slideStats.objShape'],
  ['image', 'hop.slideStats.objImage'],
  ['table', 'hop.slideStats.objTable'],
  ['chart', 'hop.slideStats.objChart'],
];

function textRow(key: StatsTextRow['key'], label: string, counts: TextCounts, fmt: (n: number) => string): StatsTextRow {
  return { key, label, words: fmt(counts.words), chars: fmt(counts.chars), charsNoSpaces: fmt(counts.charsNoSpaces) };
}

function sumCounts(...parts: TextCounts[]): TextCounts {
  return parts.reduce((a, b) => ({ chars: a.chars + b.chars, charsNoSpaces: a.charsNoSpaces + b.charsNoSpaces, words: a.words + b.words }), { chars: 0, charsNoSpaces: 0, words: 0 });
}

function slideRow(s: SlideStats, index: number, tr: StatsTranslate, fmt: (n: number) => string): StatsSlideRow {
  const untitled = s.title.trim() === '';
  const hasNotes = s.notesCounts.chars > 0;
  const flags: StatsSlideFlag[] = [];
  if (s.objects.total === 0 && !hasNotes) flags.push('empty');
  if (untitled) flags.push('noTitle');
  if (!hasNotes) flags.push('noNotes');
  const flagKey: Record<StatsSlideFlag, string> = {
    noTitle: 'hop.slideStats.flagNoTitle',
    noNotes: 'hop.slideStats.flagNoNotes',
    empty: 'hop.slideStats.flagEmpty',
  };
  return {
    slideId: s.slideId,
    index1: index + 1,
    title: untitled ? tr('hop.slideStats.untitled') : s.title,
    untitled,
    objects: fmt(s.objects.total),
    words: fmt(s.titleCounts.words + s.bodyCounts.words),
    notesChars: fmt(s.notesCounts.chars),
    talk: formatMmSs(s.estimatedTalkSeconds),
    flags,
    flagLabels: flags.map((f) => tr(flagKey[f])),
  };
}

export function buildStatsViewModel(stats: DeckStats, tr: StatsTranslate, locale: string): StatsViewModel {
  const fmt = createCountFormatter(locale);
  const total = sumCounts(stats.titleCounts, stats.bodyCounts, stats.notesCounts);
  const slidesWithoutNotes = Math.max(0, stats.slides - stats.slidesWithNotes);
  return {
    overview: [
      { key: 'slides', label: tr('hop.slideStats.slides'), value: fmt(stats.slides) },
      { key: 'talkTime', label: tr('hop.slideStats.talkTime'), value: stats.estimatedTalkLabel },
      { key: 'withoutTitle', label: tr('hop.slideStats.slidesWithoutTitle'), value: fmt(stats.slidesWithoutTitle) },
      { key: 'withoutNotes', label: tr('hop.slideStats.slidesWithoutNotes'), value: fmt(slidesWithoutNotes) },
      { key: 'tableCells', label: tr('hop.slideStats.tableCells'), value: fmt(stats.tableCells) },
    ],
    objects: OBJECT_ROWS.map(([key, labelKey]) => ({ key, label: tr(labelKey), value: fmt(stats.objects[key]) })),
    text: [
      textRow('title', tr('hop.slideStats.rowTitle'), stats.titleCounts, fmt),
      textRow('body', tr('hop.slideStats.rowBody'), stats.bodyCounts, fmt),
      textRow('notes', tr('hop.slideStats.rowNotes'), stats.notesCounts, fmt),
      textRow('total', tr('hop.slideStats.rowTotal'), total, fmt),
    ],
    slides: stats.perSlide.map((s, i) => slideRow(s, i, tr, fmt)),
    summary: tr(pluralKey('hop.slideStats.statusSummary', stats.slides, locale), { count: fmt(stats.slides), time: stats.estimatedTalkLabel }),
  };
}
