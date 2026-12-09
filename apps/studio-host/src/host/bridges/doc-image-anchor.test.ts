import { describe, expect, it } from 'vitest';
import { prepareOwnParagraph, resolveInsertAnchor, type InsertAnchor } from './doc-image-anchor';

const reader = {
  getSectionCount: () => 2,
  getParagraphCount: (sec: number) => (sec === 0 ? 5 : 3),
  getParagraphLength: (sec: number, para: number) => sec * 100 + para * 10,
};

describe('resolveInsertAnchor', () => {
  it('uses the caret paragraph and clamps the offset', () => {
    expect(resolveInsertAnchor(reader, { sectionIndex: 0, paragraphIndex: 2, charOffset: 7 }, false))
      .toEqual({ sec: 0, para: 2, offset: 7, logical: 7, kind: 'cursor' });
    expect(resolveInsertAnchor(reader, { sectionIndex: 0, paragraphIndex: 2, charOffset: 999 }, false)?.offset).toBe(20);
    expect(resolveInsertAnchor(reader, { sectionIndex: 0, paragraphIndex: 2, charOffset: -4 }, false)?.offset).toBe(0);
    expect(resolveInsertAnchor(reader, { sectionIndex: 1, paragraphIndex: 1, charOffset: 5 }, false))
      .toEqual({ sec: 1, para: 1, offset: 5, logical: 5, kind: 'cursor' });
  });

  it('puts the picture below the table when the caret is inside a cell', () => {
    expect(resolveInsertAnchor(reader, { sectionIndex: 0, paragraphIndex: 0, charOffset: 3, parentParaIndex: 3 }, false))
      .toEqual({ sec: 0, para: 3, offset: 0, logical: 0, kind: 'below-table' });
  });

  it('falls back to the end of the document without a usable caret', () => {
    const end = { sec: 1, para: 2, offset: 120, logical: 120, kind: 'document-end' };
    expect(resolveInsertAnchor(reader, null, false)).toEqual(end);
    expect(resolveInsertAnchor(reader, undefined, false)).toEqual(end);
    expect(resolveInsertAnchor(reader, { sectionIndex: 0, paragraphIndex: 1, charOffset: 0 }, true)).toEqual(end);
    expect(resolveInsertAnchor(reader, { sectionIndex: 9, paragraphIndex: 1, charOffset: 0 }, false)).toEqual(end);
    expect(resolveInsertAnchor(reader, { sectionIndex: 0, paragraphIndex: 50, charOffset: 0 }, false)).toEqual(end);
    expect(resolveInsertAnchor(reader, { sectionIndex: 0, parentParaIndex: 77 }, false)).toEqual(end);
  });

  it('reads the caret as LOGICAL: behind an inline picture it is still behind it (doc-01 / jr-03)', () => {
    // paragraph "abcdef" + one inline picture after 'c': text 6, logical 7; logical 4 = right behind the picture
    const withPicture = {
      ...reader,
      getParagraphLength: () => 6,
      getLogicalLength: () => 7,
      logicalToTextOffset: (_s: number, _p: number, logical: number) => (logical > 3 ? logical - 1 : logical),
    };
    expect(resolveInsertAnchor(withPicture, { sectionIndex: 0, paragraphIndex: 1, charOffset: 4 }, false))
      .toEqual({ sec: 0, para: 1, offset: 3, logical: 4, kind: 'cursor' });
    // a picture-only paragraph: text length 0, caret behind the picture = logical 1 (NOT clamped to 0)
    const pictureOnly = { ...reader, getParagraphLength: () => 0, getLogicalLength: () => 1, logicalToTextOffset: () => 0 };
    expect(resolveInsertAnchor(pictureOnly, { sectionIndex: 0, paragraphIndex: 1, charOffset: 1 }, false))
      .toEqual({ sec: 0, para: 1, offset: 0, logical: 1, kind: 'cursor' });
    // the document-end fallback is "behind everything" too
    expect(resolveInsertAnchor(pictureOnly, null, false)).toMatchObject({ offset: 0, logical: 1, kind: 'document-end' });
  });

  it('returns null for an empty document', () => {
    const empty = { getSectionCount: () => 1, getParagraphCount: () => 0, getParagraphLength: () => 0 };
    expect(resolveInsertAnchor(empty, null, false)).toBeNull();
  });
});

/** A paragraph model rich enough to check the ORDER of engine calls and the offsets handed to them. */
function fakeSplitter(textLength: number, logicalLength = textLength, controlPositions?: number[]) {
  const calls: string[] = [];
  return {
    calls,
    wasm: {
      getParagraphLength: () => textLength,
      getLogicalLength: () => logicalLength,
      ...(controlPositions ? { getControlTextPositions: () => controlPositions } : {}),
      splitParagraph: (_s: number, p: number, off: number) => {
        calls.push(`split@${p}:${off}`);
        return JSON.stringify({ ok: true });
      },
    },
  };
}

const cursorAt = (offset: number, para = 4, logical = offset): InsertAnchor => ({ sec: 0, para, offset, logical, kind: 'cursor' });
const own = (para: number) => ({ para, offset: 0, logical: 0 });

describe('prepareOwnParagraph', () => {
  it('inline placement never splits', () => {
    const f = fakeSplitter(20);
    expect(prepareOwnParagraph(f.wasm, cursorAt(7), 'inline')).toEqual({ para: 4, offset: 7, logical: 7 });
    expect(f.calls).toEqual([]);
  });

  it('uses an empty paragraph as is', () => {
    const f = fakeSplitter(0);
    expect(prepareOwnParagraph(f.wasm, cursorAt(0), 'own-paragraph')).toEqual(own(4));
    expect(f.calls).toEqual([]);
  });

  it('caret at the start: one split at 0, picture stays in the emptied original', () => {
    const f = fakeSplitter(20);
    expect(prepareOwnParagraph(f.wasm, cursorAt(0), 'own-paragraph')).toEqual(own(4));
    expect(f.calls).toEqual(['split@4:0']);
  });

  it('caret at the end: one split at the end, picture goes into the new last paragraph', () => {
    const f = fakeSplitter(20);
    expect(prepareOwnParagraph(f.wasm, cursorAt(20), 'own-paragraph')).toEqual(own(5));
    expect(f.calls).toEqual(['split@4:20']);
  });

  it('caret in the middle: two splits at the caret, picture goes into the paragraph in between', () => {
    const f = fakeSplitter(20);
    expect(prepareOwnParagraph(f.wasm, cursorAt(8), 'own-paragraph')).toEqual(own(5));
    expect(f.calls).toEqual(['split@4:8', 'split@4:8']);
  });

  it('splits at the LOGICAL caret as is when inline controls precede it', () => {
    // 20 text chars + 1 inline control before text offset 8: logical length 21, caret logical 9 (text 8)
    const f = fakeSplitter(20, 21);
    expect(prepareOwnParagraph(f.wasm, cursorAt(8, 4, 9), 'own-paragraph')).toEqual(own(5));
    expect(f.calls).toEqual(['split@4:9', 'split@4:9']);
    const atEnd = fakeSplitter(20, 21);
    expect(prepareOwnParagraph(atEnd.wasm, cursorAt(20, 4, 21), 'own-paragraph')).toEqual(own(5));
    expect(atEnd.calls).toEqual(['split@4:21']);
  });

  it('a caret behind a picture-only paragraph appends: the next picture goes AFTER it (doc-01 / jr-03)', () => {
    // text 0, one picture: logical length 1; the caret returned by the previous insert is logical 1
    const f = fakeSplitter(0, 1);
    expect(prepareOwnParagraph(f.wasm, cursorAt(0, 4, 1), 'own-paragraph')).toEqual(own(5));
    expect(f.calls).toEqual(['split@4:1']);
    // a caret in FRONT of that picture still puts the new one before it
    const front = fakeSplitter(0, 1);
    expect(prepareOwnParagraph(front.wasm, cursorAt(0, 4, 0), 'own-paragraph')).toEqual(own(4));
    expect(front.calls).toEqual(['split@4:0']);
  });

  it('below a table: splits after the owner paragraph content in either placement', () => {
    const f = fakeSplitter(0, 1);
    const anchor: InsertAnchor = { sec: 0, para: 3, offset: 0, logical: 0, kind: 'below-table' };
    expect(prepareOwnParagraph(f.wasm, anchor, 'inline')).toEqual(own(4));
    expect(f.calls).toEqual(['split@3:1']);
  });

  it('aborts when the engine rejects the split', () => {
    const wasm = { ...fakeSplitter(20).wasm, splitParagraph: () => JSON.stringify({ ok: false }) };
    expect(() => prepareOwnParagraph(wasm, cursorAt(8), 'own-paragraph')).toThrow();
  });

  describe('inline order behind earlier pictures', () => {
    it('lifts the offset past the text in an empty paragraph (raw positions 0,1 are handed out)', () => {
      // an empty paragraph hands out raw positions 0, 1, ...; two pictures sit before the caret (logical 2)
      const f = fakeSplitter(0, 2, [0, 1]);
      expect(prepareOwnParagraph(f.wasm, cursorAt(0, 4, 2), 'inline')).toEqual({ para: 4, offset: 1, logical: 2 });
    });

    it('lifts the offset to the raw position of the last picture before the caret', () => {
      // the first picture was bumped to raw 4 although the caret text offset is 3
      const f = fakeSplitter(6, 7, [4]);
      expect(prepareOwnParagraph(f.wasm, cursorAt(3, 0, 4), 'inline')).toMatchObject({ offset: 4, logical: 4 });
    });

    it('skips structural controls at the head of the control list', () => {
      // paragraph 0 of a section: two structural controls (raw 0) + two pictures in 3 chars of text
      const f = fakeSplitter(3, 5, [0, 0, 1, 2]);
      expect(prepareOwnParagraph(f.wasm, cursorAt(1, 0, 2), 'inline')).toMatchObject({ offset: 1, logical: 2 });
      const behindSecond = fakeSplitter(3, 5, [0, 0, 1, 2]);
      expect(prepareOwnParagraph(behindSecond.wasm, cursorAt(2, 0, 4), 'inline')).toMatchObject({ offset: 2, logical: 4 });
    });

    it('never moves the offset backwards', () => {
      const g = fakeSplitter(5, 6, [1]);
      expect(prepareOwnParagraph(g.wasm, cursorAt(4, 0, 5), 'inline').offset).toBe(4);
    });
  });
});

