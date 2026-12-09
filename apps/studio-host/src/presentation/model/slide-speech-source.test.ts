import { describe, expect, it } from 'vitest';
import { bodyBox, chartEl, deckOf, sampleDeck, shapeEl, slideOf, tableEl, titleBox } from '../test-support/deck-fixtures';
import { buildSpeechLabels, collectSlideSegments, hasReadableContent, type SpeechTranslate } from './slide-speech-source';

const tr: SpeechTranslate = (key, params) => {
  const table: Record<string, string> = {
    'hop.slideSpeech.labelNotes': 'NOTES', 'hop.slideSpeech.labelTable': 'TABLE', 'hop.slideSpeech.labelChart': 'CHART',
    'hop.slideSpeech.labelImage': 'PIC', 'hop.slideSpeech.labelRow': 'ROW {n}', 'hop.slideSpeech.labelSlide': 'SLIDE {index}/{total}',
  };
  let out = table[key] ?? key;
  for (const [k, v] of Object.entries(params ?? {})) out = out.replace(`{${k}}`, String(v));
  return out;
};

describe('slide speech source', () => {
  it('starts with the slide label, then title and body, with element ids for the highlight', () => {
    const deck = sampleDeck();
    const segs = collectSlideSegments(deck, 1, { includeNotes: false, tr });
    expect(segs[0]).toEqual({ text: 'SLIDE 2/3', part: 'label', elementId: null });
    expect(segs[1]).toMatchObject({ text: '시장 현황', part: 'title', elementId: 't2' });
    expect(segs.find((s) => s.part === 'body')?.elementId).toBe('b2');
    expect(segs.some((s) => s.part === 'notes')).toBe(false);
    const table = segs.filter((s) => s.part === 'table');
    expect(table[0].text).toBe('TABLE');
    expect(table[1].text).toBe('ROW 1: 분기, 매출');
    expect(table.every((s) => s.elementId === 'tbl2')).toBe(true);
  });

  it('adds the notes behind a spoken label only when asked', () => {
    const deck = sampleDeck();
    const without = collectSlideSegments(deck, 0, { includeNotes: false, tr });
    const withNotes = collectSlideSegments(deck, 0, { includeNotes: true, tr });
    expect(without.some((s) => s.part === 'notes')).toBe(false);
    const notes = withNotes.filter((s) => s.part === 'notes');
    expect(notes[0].text).toBe('NOTES');
    expect(notes.map((s) => s.text).join(' ')).toContain('인사말을 합니다.');
    expect(notes.every((s) => s.elementId === null)).toBe(true);
  });

  it('reads charts and shapes', () => {
    const segs = collectSlideSegments(sampleDeck(), 2, { includeNotes: false, tr });
    expect(segs.some((s) => s.part === 'chart' && s.elementId === 'cht3')).toBe(true);
    expect(segs.some((s) => s.text.includes('핵심 성과'))).toBe(true);
  });

  it('returns nothing for blank slides, unknown indexes and slides with only a label', () => {
    const deck = deckOf([slideOf('e', '', []), slideOf('t', 'T', [titleBox('t', 'T'), bodyBox('b', ['x']), tableEl('x', [['a']]), chartEl('c'), shapeEl('s', 'S')])]);
    expect(collectSlideSegments(deck, 0, { includeNotes: true, tr })).toEqual([]);
    expect(collectSlideSegments(deck, 5, { includeNotes: true, tr })).toEqual([]);
    expect(collectSlideSegments(deck, -1, { includeNotes: true, tr })).toEqual([]);
    expect(hasReadableContent([{ text: 'SLIDE', part: 'label', elementId: null }])).toBe(false);
  });

  it('reads a slide that only has notes when notes are included', () => {
    const deck = deckOf([slideOf('n', '', [], 'Only a script.')]);
    expect(collectSlideSegments(deck, 0, { includeNotes: false, tr })).toEqual([]);
    const segs = collectSlideSegments(deck, 0, { includeNotes: true, tr });
    expect(segs.map((s) => s.part)).toEqual(['label', 'notes', 'notes']);
  });

  it('keeps every unit short enough for Android TTS', () => {
    const long = '가나다라마바사 '.repeat(200);
    const deck = deckOf([slideOf('l', 'L', [titleBox('t', 'L'), bodyBox('b', [long])], long)]);
    const segs = collectSlideSegments(deck, 0, { includeNotes: true, tr });
    expect(segs.length).toBeGreaterThan(5);
    expect(Math.max(...segs.map((s) => s.text.length))).toBeLessThanOrEqual(200);
  });

  it('builds all label kinds from the translator', () => {
    const labels = buildSpeechLabels(tr);
    expect(labels.row?.(3)).toBe('ROW 3');
    expect(labels.slide?.(2, 9)).toBe('SLIDE 2/9');
    expect([labels.notes, labels.table, labels.chart, labels.image]).toEqual(['NOTES', 'TABLE', 'CHART', 'PIC']);
  });
});
