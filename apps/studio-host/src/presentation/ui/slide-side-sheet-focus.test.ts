import { describe, expect, it } from 'vitest';
import { sideSheetEscapeAction } from './slide-side-sheet-focus';

describe('sideSheetEscapeAction (slide-08 Esc ladder)', () => {
  const esc = { key: 'Escape', targetIsTextEntry: false, edited: false };

  it('closes an unedited sheet on Esc from the grid', () => {
    expect(sideSheetEscapeAction(esc)).toBe('close');
  });

  it('never discards edits: an edited sheet stays open and the focus leaves it', () => {
    expect(sideSheetEscapeAction({ ...esc, edited: true })).toBe('leave');
  });

  it('leaves Esc to a cell editor / text field, an IME composition or a handler that already used it', () => {
    expect(sideSheetEscapeAction({ ...esc, targetIsTextEntry: true })).toBe('none');
    expect(sideSheetEscapeAction({ ...esc, isComposing: true })).toBe('none');
    expect(sideSheetEscapeAction({ ...esc, keyCode: 229 })).toBe('none');
    expect(sideSheetEscapeAction({ ...esc, defaultPrevented: true })).toBe('none');
  });

  it('ignores other keys', () => {
    expect(sideSheetEscapeAction({ ...esc, key: 'Enter' })).toBe('none');
  });
});
