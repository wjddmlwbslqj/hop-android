import { describe, expect, it } from 'vitest';
import {
  MIRROR_RADIUS,
  chooseMirrorWindow,
  computeSurfaceBox,
  extractCompositionText,
  findDiff,
  normalizeNewlines,
  planBeforeInput,
  planSurfaceEdit,
  sameSnapshot,
  scalarLength,
  scalarToUtf16,
  utf16ToScalar,
  wordRangeAt,
} from './android-ime-model';

const snap = (value: string, selStart: number, selEnd = selStart) => ({ value, selStart, selEnd });

describe('UTF-16 and scalar offsets', () => {
  it('counts astral characters as one scalar', () => {
    expect(scalarLength('a😀b')).toBe(3);
    expect(scalarLength('한글')).toBe(2);
    expect(scalarLength('')).toBe(0);
  });

  it('maps UTF-16 offsets to scalar offsets and back', () => {
    const text = 'ab😀c👍🏽d';
    expect(utf16ToScalar(text, 0)).toBe(0);
    expect(utf16ToScalar(text, 2)).toBe(2);
    expect(utf16ToScalar(text, 4)).toBe(3);
    expect(utf16ToScalar(text, 5)).toBe(4);
    expect(utf16ToScalar(text, 99)).toBe(scalarLength(text));
    expect(scalarToUtf16(text, 3)).toBe(4);
    expect(scalarToUtf16(text, 4)).toBe(5);
    expect(scalarToUtf16(text, 99)).toBe(text.length);
    for (let i = 0; i <= scalarLength(text); i += 1) {
      expect(utf16ToScalar(text, scalarToUtf16(text, i))).toBe(i);
    }
  });

  it('normalizes CR and CRLF newlines', () => {
    expect(normalizeNewlines('a\r\nb\rc\nd')).toBe('a\nb\nc\nd');
    expect(normalizeNewlines('plain')).toBe('plain');
  });
});

describe('findDiff', () => {
  it('returns null for identical text', () => {
    expect(findDiff('abc', 'abc', 1)).toBeNull();
  });

  it('places an insertion into a repeated run at the preferred position', () => {
    expect(findDiff('aa', 'aaa', 0)).toEqual({ from: 0, removed: '', inserted: 'a' });
    expect(findDiff('aa', 'aaa', 1)).toEqual({ from: 1, removed: '', inserted: 'a' });
    expect(findDiff('aa', 'aaa', 2)).toEqual({ from: 2, removed: '', inserted: 'a' });
  });

  it('places a deletion inside a repeated run at the preferred position', () => {
    expect(findDiff('aaa', 'aa', 0)).toEqual({ from: 0, removed: 'a', inserted: '' });
    expect(findDiff('aaa', 'aa', 2)).toEqual({ from: 2, removed: 'a', inserted: '' });
  });

  it('describes an autocorrect replacement', () => {
    expect(findDiff('hello wrold', 'hello world', 11)).toEqual({ from: 7, removed: 'ro', inserted: 'or' });
  });

  it('handles Hangul and appended text', () => {
    expect(findDiff('안녕', '안녕하', 2)).toEqual({ from: 2, removed: '', inserted: '하' });
    expect(findDiff('한', '하', 1)).toEqual({ from: 0, removed: '한', inserted: '하' });
  });

  it('never splits a surrogate pair', () => {
    expect(findDiff('x😀y', 'x😁y', 3)).toEqual({ from: 1, removed: '😀', inserted: '😁' });
    expect(findDiff('abc😀d', 'abc😀Xd', 5)).toEqual({ from: 5, removed: '', inserted: 'X' });
    expect(findDiff('a😀', 'a', 1)).toEqual({ from: 1, removed: '😀', inserted: '' });
  });
});

describe('extractCompositionText', () => {
  const head = '나는 ';
  const tail = ' 끝';
  it('returns the region between head and tail', () => {
    expect(extractCompositionText('나는 ㅎ 끝', head, tail)).toBe('ㅎ');
    expect(extractCompositionText('나는 한국 끝', head, tail)).toBe('한국');
    expect(extractCompositionText('나는  끝', head, tail)).toBe('');
  });

  it('returns null when the IME rewrote outside the region', () => {
    expect(extractCompositionText('나는한국 끝', head, tail)).toBeNull();
    expect(extractCompositionText('나는 한국', head, tail)).toBeNull();
    expect(extractCompositionText('나', head, tail)).toBeNull();
  });

  it('works with an empty mirror', () => {
    expect(extractCompositionText('한', '', '')).toBe('한');
  });
});

describe('chooseMirrorWindow', () => {
  it('mirrors a short paragraph completely', () => {
    expect(chooseMirrorWindow(10, 4, 4, null)).toEqual({ start: 0, tailSkip: 0 });
  });

  it('centres a window on the caret in a long paragraph', () => {
    const win = chooseMirrorWindow(2000, 1000, 1000, null);
    expect(win).toEqual({ start: 1000 - MIRROR_RADIUS, tailSkip: 2000 - (1000 + MIRROR_RADIUS) });
  });

  it('keeps the current window while the caret stays inside it', () => {
    const win = chooseMirrorWindow(2000, 1000, 1000, null);
    // Typing ten characters grows the paragraph and moves the caret; the window holds.
    expect(chooseMirrorWindow(2010, 1010, 1010, win)).toBe(win);
  });

  it('recentres when the caret nears a cut edge', () => {
    const win = chooseMirrorWindow(2000, 1000, 1000, null);
    const moved = chooseMirrorWindow(2000, win.start + 2, win.start + 2, win);
    expect(moved).not.toBe(win);
    expect(moved.start).toBe(win.start + 2 - MIRROR_RADIUS);
  });

  it('recentres when the paragraph shrinks below the window', () => {
    const win = { start: 50, tailSkip: 0 };
    expect(chooseMirrorWindow(10, 3, 3, win)).toEqual({ start: 0, tailSkip: 0 });
  });
});

describe('planSurfaceEdit', () => {
  it('ignores an unchanged value (ghost input after commit)', () => {
    expect(planSurfaceEdit(snap('한글', 2), snap('한글', 2))).toEqual([]);
  });

  it('plans a plain insertion at the caret', () => {
    expect(planSurfaceEdit(snap('ab', 1), snap('aXb', 2))).toEqual([
      { kind: 'caret', at: 1 },
      { kind: 'text', text: 'X' },
    ]);
  });

  it('plans a single backspace and a single forward delete', () => {
    expect(planSurfaceEdit(snap('abc', 2), snap('ac', 1))).toEqual([
      { kind: 'caret', at: 2 },
      { kind: 'backspace' },
    ]);
    expect(planSurfaceEdit(snap('abc', 1), snap('ac', 1))).toEqual([
      { kind: 'caret', at: 1 },
      { kind: 'delete' },
    ]);
  });

  it('plans an emoji backspace in scalar offsets', () => {
    expect(planSurfaceEdit(snap('a😀', 3), snap('a', 1))).toEqual([
      { kind: 'caret', at: 2 },
      { kind: 'backspace' },
    ]);
  });

  it('selects multi-scalar deletions (word delete, grapheme clusters)', () => {
    expect(planSurfaceEdit(snap('hello world', 11), snap('hello ', 6))).toEqual([
      { kind: 'select', from: 6, to: 11 },
      { kind: 'backspace' },
    ]);
    expect(planSurfaceEdit(snap('x👍🏽', 5), snap('x', 1))).toEqual([
      { kind: 'select', from: 1, to: 3 },
      { kind: 'backspace' },
    ]);
  });

  it('plans an autocorrect replacement as select + text', () => {
    expect(planSurfaceEdit(snap('hello wrold', 11), snap('hello world', 11))).toEqual([
      { kind: 'select', from: 7, to: 9 },
      { kind: 'text', text: 'or' },
    ]);
  });

  it('replaces a selection that the user typed over', () => {
    expect(planSurfaceEdit(snap('abcd', 1, 3), snap('aZd', 2))).toEqual([
      { kind: 'select', from: 1, to: 3 },
      { kind: 'text', text: 'Z' },
    ]);
  });

  it('turns committed newlines into paragraph splits', () => {
    expect(planSurfaceEdit(snap('ab', 1), snap('a1\n2\r\n3b', 7))).toEqual([
      { kind: 'caret', at: 1 },
      { kind: 'text', text: '1' },
      { kind: 'enter' },
      { kind: 'text', text: '2' },
      { kind: 'enter' },
      { kind: 'text', text: '3' },
    ]);
    expect(planSurfaceEdit(snap('ab', 2), snap('ab\n', 3))).toEqual([
      { kind: 'caret', at: 2 },
      { kind: 'enter' },
    ]);
  });

  it('places a repeated-letter insertion where the textarea caret is', () => {
    expect(planSurfaceEdit(snap('aa', 0), snap('aaa', 1))).toEqual([
      { kind: 'caret', at: 0 },
      { kind: 'text', text: 'a' },
    ]);
  });
});

describe('planBeforeInput', () => {
  const sel = (selStart: number, selEnd: number, length: number) => ({ selStart, selEnd, length });

  it('routes line breaks to the document', () => {
    expect(planBeforeInput('insertParagraph', null, sel(1, 1, 3), false)).toBe('enter');
    expect(planBeforeInput('insertLineBreak', null, sel(1, 1, 3), true)).toBe('enter');
    expect(planBeforeInput('insertText', '\n', sel(1, 1, 3), false)).toBe('enter');
    expect(planBeforeInput('insertText', 'a\nb', sel(1, 1, 3), false)).toBe('native');
  });

  it('routes deletes at the mirror boundary to the document', () => {
    expect(planBeforeInput('deleteContentBackward', null, sel(0, 0, 3), false)).toBe('backspace');
    expect(planBeforeInput('deleteWordBackward', null, sel(0, 0, 3), false)).toBe('backspace');
    expect(planBeforeInput('deleteContentForward', null, sel(3, 3, 3), false)).toBe('delete');
  });

  it('leaves in-text deletes, selections and composition to the textarea', () => {
    expect(planBeforeInput('deleteContentBackward', null, sel(2, 2, 3), false)).toBe('native');
    expect(planBeforeInput('deleteContentBackward', null, sel(0, 2, 3), false)).toBe('native');
    expect(planBeforeInput('deleteContentBackward', null, sel(0, 0, 3), true)).toBe('native');
    expect(planBeforeInput('insertText', 'a', sel(0, 0, 0), false)).toBe('native');
  });
});

describe('wordRangeAt', () => {
  it('finds the word at or just before an offset', () => {
    expect(wordRangeAt('hello world', 1)).toEqual({ from: 0, to: 5 });
    expect(wordRangeAt('hello world', 5)).toEqual({ from: 0, to: 5 });
    expect(wordRangeAt('hello world', 6)).toEqual({ from: 6, to: 11 });
    expect(wordRangeAt('문서를 편집', 1)).toEqual({ from: 0, to: 3 });
  });

  it('returns null away from words', () => {
    expect(wordRangeAt('  ', 1)).toBeNull();
    expect(wordRangeAt('', 0)).toBeNull();
  });

  it('counts astral characters as one scalar', () => {
    expect(wordRangeAt('😀 ab', 3)).toEqual({ from: 2, to: 4 });
  });
});

describe('computeSurfaceBox', () => {
  it('places the surface on the caret in content coordinates', () => {
    expect(computeSurfaceBox({ x: 100, y: 50, height: 20 }, 1.5, 10, 300)).toEqual({
      left: 160,
      top: 375,
      width: 60,
      height: 30,
      fontSize: 24,
    });
  });

  it('keeps a usable minimum size and a width cap', () => {
    const tiny = computeSurfaceBox({ x: 0, y: 0, height: 2 }, 0, 0, 0);
    expect(tiny.height).toBe(12);
    expect(tiny.width).toBe(24);
    expect(tiny.fontSize).toBe(10);
    expect(computeSurfaceBox({ x: 0, y: 0, height: 400 }, 1, 0, 0).width).toBe(160);
  });
});

describe('sameSnapshot', () => {
  it('compares value and selection', () => {
    expect(sameSnapshot(snap('a', 1), snap('a', 1))).toBe(true);
    expect(sameSnapshot(snap('a', 1), snap('a', 0))).toBe(false);
    expect(sameSnapshot(null, null)).toBe(true);
    expect(sameSnapshot(snap('a', 1), null)).toBe(false);
  });
});
