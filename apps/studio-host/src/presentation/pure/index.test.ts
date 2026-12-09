import { describe, expect, it } from 'vitest';
import { sampleDeck } from '../test-support/deck-fixtures';
import * as pure from './index';

describe('presentation/pure barrel', () => {
  it('exposes the documented functions', () => {
    const names = [
      'findInDeck', 'nextMatch', 'nextMatchIndex', 'planReplace', 'planReplaceAll', 'computeDeckStats', 'estimateTalkSeconds',
      'formatMmSs', 'buildSlideSpeechUnits', 'buildSlideSpeechSegments', 'deckToMarkdown', 'buildHandoutModel',
      'handoutToDocxDocument', 'buildDeckDraft', 'buildDeckDraftFromHeadings', 'deckDraftToDeck', 'flattenDeckToOutline',
      'applyOutlineEdits', 'outlineEnter', 'outlineIndent', 'outlineOutdent', 'outlineMove', 'outlineRemove', 'outlineSetText',
      'pickElementStyle', 'applyElementStyle', 'tableElementFromSnapshot', 'snapshotFromTableElement',
    ] as const;
    for (const name of names) expect(typeof pure[name], name).toBe('function');
  });

  it('runs a find -> replace -> stats -> outline chain on one deck without mutating it', () => {
    const deck = sampleDeck();
    const before = JSON.stringify(deck);
    const found = pure.findInDeck(deck, '점유율', { includeNotes: true });
    expect(found.matches.length).toBeGreaterThan(0);
    const plan = pure.planReplaceAll(deck, '점유율', {}, '시장점유율');
    expect(plan.count).toBeGreaterThan(0);
    expect(pure.findInDeck(plan.deck, '시장점유율', { includeNotes: true }).matches.length).toBeGreaterThanOrEqual(plan.count);
    expect(pure.computeDeckStats(plan.deck).slides).toBe(deck.slides.length);
    const rows = pure.flattenDeckToOutline(plan.deck, { includeNotes: true });
    const back = pure.applyOutlineEdits(plan.deck, rows, { lang: 'ko', includeNotes: true });
    expect(back.changed).toBe(false);
    expect(JSON.stringify(deck)).toBe(before);
  });
});
