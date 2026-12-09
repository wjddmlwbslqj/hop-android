import { describe, expect, it } from 'vitest';
import { runRangeFor } from './find-highlight-map';

describe('runRangeFor', () => {
  it('maps a match inside one run', () => {
    expect(runRangeFor(['hello world'], 6, 11)).toEqual({ startRun: 0, startOffset: 6, endRun: 0, endOffset: 11 });
  });

  it('maps a match that spans several runs (formatting boundaries)', () => {
    expect(runRangeFor(['ab', 'cd', 'ef'], 1, 5)).toEqual({ startRun: 0, startOffset: 1, endRun: 2, endOffset: 1 });
  });

  it('a match ending exactly at a run boundary ends in that run, one starting there starts in the next run', () => {
    expect(runRangeFor(['ab', 'cd'], 0, 2)).toEqual({ startRun: 0, startOffset: 0, endRun: 0, endOffset: 2 });
    expect(runRangeFor(['ab', 'cd'], 2, 4)).toEqual({ startRun: 1, startOffset: 0, endRun: 1, endOffset: 2 });
  });

  it('skips zero-length runs but keeps run indices aligned with the rendered spans', () => {
    expect(runRangeFor(['', 'ab', '', 'cd'], 1, 3)).toEqual({ startRun: 1, startOffset: 1, endRun: 3, endOffset: 1 });
  });

  it('is UTF-16 offset based (Korean syllables and surrogate pairs)', () => {
    expect(runRangeFor(['안녕하세요'], 2, 4)).toEqual({ startRun: 0, startOffset: 2, endRun: 0, endOffset: 4 });
    expect(runRangeFor(['a😀b'], 1, 3)).toEqual({ startRun: 0, startOffset: 1, endRun: 0, endOffset: 3 });
  });

  it('returns null for empty, reversed or out-of-range matches and empty paragraphs', () => {
    expect(runRangeFor(['abc'], 2, 2)).toBeNull();
    expect(runRangeFor(['abc'], 3, 1)).toBeNull();
    expect(runRangeFor(['abc'], 5, 7)).toBeNull();
    expect(runRangeFor(['abc'], -1, 2)).toBeNull();
    expect(runRangeFor([], 0, 1)).toBeNull();
    expect(runRangeFor([''], 0, 1)).toBeNull();
  });
});
