import { describe, expect, it } from 'vitest';
import { bodyBox, chartEl, deckOf, para, run, sampleDeck, shapeEl, slideOf, textBox } from '../test-support/deck-fixtures';
import { describeFormatState } from './slide-format-state';

const flags = { canUndo: true, canRedo: false, painterArmed: false };

describe('describeFormatState', () => {
  it('reports an empty selection on the active slide', () => {
    const state = describeFormatState(sampleDeck(), null, flags);
    expect(state).toMatchObject({
      hasSelection: false, kind: null, text: null, bullet: false, numbered: false, canBullet: false,
      canUndo: true, canRedo: false, canDeleteSlide: true, slideIndex: 0, slideCount: 3, painterArmed: false,
    });
  });

  it('reads the toggles of a selected text box', () => {
    const deck = deckOf([
      slideOf('s1', 'a', [textBox('t', [para([run('굵게', { bold: true, strikethrough: true, fontSize: 24, fontFamily: 'Pretendard' })])])]),
    ]);
    const state = describeFormatState(deck, 't', flags);
    expect(state.kind).toBe('text');
    expect(state.text).toMatchObject({ bold: true, italic: false, underline: false, strikethrough: true, size: 24, family: 'Pretendard' });
    expect(state.canBullet).toBe(true);
    expect(state.canDeleteSlide).toBe(false);
  });

  it('knows bullets and numbering of text boxes, but not of shapes', () => {
    const deck = deckOf([
      slideOf('s1', 'a', [bodyBox('b', ['하나', '둘'], 1, 'bullet'), bodyBox('n', ['하나'], 2, 'number'), shapeEl('shp', '도형', 3)]),
    ]);
    expect(describeFormatState(deck, 'b', flags)).toMatchObject({ bullet: true, numbered: false, canBullet: true });
    expect(describeFormatState(deck, 'n', flags)).toMatchObject({ bullet: false, numbered: true, canBullet: true });
    expect(describeFormatState(deck, 'shp', flags)).toMatchObject({ kind: 'shape', bullet: false, numbered: false, canBullet: false });
    expect(describeFormatState(deck, 'shp', flags).text).not.toBeNull();
  });

  it('has no text state for charts and ignores ids that are not on the active slide', () => {
    const deck = deckOf([slideOf('s1', 'a', [chartEl('c')]), slideOf('s2', 'b', [textBox('other', ['x'])])]);
    expect(describeFormatState(deck, 'c', flags)).toMatchObject({ kind: 'chart', text: null, hasSelection: true });
    expect(describeFormatState(deck, 'other', flags)).toMatchObject({ hasSelection: false, kind: null });
    expect(describeFormatState(deck, 'ghost', flags).hasSelection).toBe(false);
  });

  it('clamps a stale active slide index and passes the flags through', () => {
    const deck = { ...sampleDeck(), activeSlideIndex: 99 };
    const state = describeFormatState(deck, null, { canUndo: false, canRedo: true, painterArmed: true });
    expect(state.slideIndex).toBe(2);
    expect(state).toMatchObject({ canUndo: false, canRedo: true, painterArmed: true, canDeleteSlide: true });
  });
});
