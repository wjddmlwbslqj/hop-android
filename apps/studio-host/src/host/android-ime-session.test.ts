import { describe, expect, it, vi } from 'vitest';
import type { ImeInputHandler, ImePosition } from './android-ime-document';
import { AndroidImeSession } from './android-ime-session';

const chars = (text: string) => [...text];

/** A one-section document with upstream-like composition, input and key semantics. */
function createFakeHandler(paragraphs: string[], caret: { para: number; offset: number }) {
  const doc = paragraphs.map(chars);
  let pos: ImePosition = { sectionIndex: 0, paragraphIndex: caret.para, charOffset: caret.offset };
  let anchor: ImePosition | null = null;
  let compositionAnchor: ImePosition | null = null;
  let compositionLength = 0;
  const history: string[] = [];
  const ordered = () => {
    if (!anchor) return null;
    const before = anchor.paragraphIndex < pos.paragraphIndex
      || (anchor.paragraphIndex === pos.paragraphIndex && anchor.charOffset <= pos.charOffset);
    return before ? { start: { ...anchor }, end: { ...pos } } : { start: { ...pos }, end: { ...anchor } };
  };
  const deleteSelection = () => {
    const sel = ordered();
    anchor = null;
    if (!sel) return;
    const { start, end } = sel;
    const merged = [...doc[start.paragraphIndex].slice(0, start.charOffset), ...doc[end.paragraphIndex].slice(end.charOffset)];
    doc.splice(start.paragraphIndex, end.paragraphIndex - start.paragraphIndex + 1, merged);
    pos = { ...start };
    history.push('delete-selection');
  };
  const replaceAt = (at: ImePosition, count: number, text: string) => {
    doc[at.paragraphIndex].splice(at.charOffset, count, ...chars(text));
  };
  const keys: Record<string, () => void> = {
    Enter: () => {
      if (anchor) deleteSelection();
      const line = doc[pos.paragraphIndex];
      doc.splice(pos.paragraphIndex, 1, line.slice(0, pos.charOffset), line.slice(pos.charOffset));
      pos = { sectionIndex: 0, paragraphIndex: pos.paragraphIndex + 1, charOffset: 0 };
      history.push('split');
    },
    Backspace: () => {
      if (anchor) return deleteSelection();
      if (pos.charOffset > 0) {
        replaceAt({ ...pos, charOffset: pos.charOffset - 1 }, 1, '');
        pos = { ...pos, charOffset: pos.charOffset - 1 };
      } else if (pos.paragraphIndex > 0) {
        const prevLen = doc[pos.paragraphIndex - 1].length;
        doc.splice(pos.paragraphIndex - 1, 2, [...doc[pos.paragraphIndex - 1], ...doc[pos.paragraphIndex]]);
        pos = { sectionIndex: 0, paragraphIndex: pos.paragraphIndex - 1, charOffset: prevLen };
      }
      history.push('backspace');
    },
    Delete: () => {
      if (anchor) return deleteSelection();
      replaceAt(pos, 1, '');
      history.push('delete');
    },
  };
  const ih = {
    textarea: { value: '' } as HTMLTextAreaElement,
    isComposing: false,
    refuseComposition: false,
    _pendingNavAfterIME: null as { key?: string } | null,
    cursor: {
      getPosition: () => ({ ...pos }),
      getRect: () => ({ pageIndex: 0, x: 0, y: 0, height: 10 }),
      hasSelection: () => anchor !== null,
      getSelectionOrdered: ordered,
      clearSelection: () => { anchor = null; },
      setAnchor: () => { anchor ??= { ...pos }; },
      moveTo: (next: ImePosition) => { pos = { ...next }; },
    },
    wasm: {
      getTextRange: (_s: number, p: number, off: number, count: number) => doc[p].slice(off, off + count).join(''),
      getParagraphLength: (_s: number, p: number) => doc[p].length,
      getTextInCell: () => '',
      getTextInCellByPath: () => '',
      getCellParagraphLength: () => 0,
      getCellParagraphLengthByPath: () => 0,
    },
    isActive: () => true,
    onCompositionStart() {
      if (anchor) deleteSelection();
      if (this.refuseComposition) return;
      this.isComposing = true;
      compositionAnchor = { ...pos };
      compositionLength = 0;
    },
    onInput() {
      const text = this.textarea.value;
      if (this.isComposing && compositionAnchor) {
        replaceAt(compositionAnchor, compositionLength, text);
        compositionLength = chars(text).length;
        pos = { ...compositionAnchor, charOffset: compositionAnchor.charOffset + compositionLength };
        return;
      }
      this.textarea.value = '';
      if (!text) return;
      if (anchor) deleteSelection();
      replaceAt(pos, 0, text);
      pos = { ...pos, charOffset: pos.charOffset + chars(text).length };
      history.push(`insert:${text}`);
    },
    onCompositionEnd() {
      if (this.isComposing && compositionLength > 0 && compositionAnchor) {
        history.push(`compose:${doc[compositionAnchor.paragraphIndex].slice(compositionAnchor.charOffset, compositionAnchor.charOffset + compositionLength).join('')}`);
      }
      this.isComposing = false;
      compositionAnchor = null;
      compositionLength = 0;
      this.textarea.value = '';
    },
    handleDocumentNavigationKey: (event: KeyboardEvent) => keys[event.key]?.(),
    updateCaret: vi.fn(),
    onKeyDownBound(event: KeyboardEvent) {
      if (event.keyCode === 229 || event.isComposing) return;
      if (keys[event.key]) {
        event.preventDefault();
        keys[event.key]();
      }
    },
    onCopyBound: vi.fn(),
    onCutBound: vi.fn(),
    onPasteBound: vi.fn(),
    onInputBlurBound: vi.fn(),
  };
  return {
    ih: ih as typeof ih & ImeInputHandler,
    text: () => doc.map((line) => line.join('')),
    position: () => ({ ...pos }),
    history,
  };
}

function createSurface() {
  const surface = {
    value: '',
    selectionStart: 0 as number | null,
    selectionEnd: 0 as number | null,
    writes: 0,
    setSelectionRange(start: number, end: number) {
      this.selectionStart = start;
      this.selectionEnd = end;
      this.writes += 1;
    },
    /** What the IME does natively before an input event. */
    edit(value: string, selStart: number, selEnd = selStart) {
      this.value = value;
      this.selectionStart = selStart;
      this.selectionEnd = selEnd;
    },
  };
  return surface;
}

const keyEvent = (key: 'Enter' | 'Backspace' | 'Delete') => ({ key }) as KeyboardEvent;

function setup(paragraphs: string[], caret: { para: number; offset: number }) {
  const fake = createFakeHandler(paragraphs, caret);
  const surface = createSurface();
  const session = new AndroidImeSession(fake.ih, surface, keyEvent);
  session.syncFromDocument();
  surface.writes = 0;
  return { ...fake, surface, session };
}

function beforeInput(inputType: string, data: string | null = null) {
  return { inputType, data, cancelable: true, preventDefault: vi.fn() } as unknown as InputEvent & {
    preventDefault: ReturnType<typeof vi.fn>;
  };
}

function keyDown(key: string, keyCode: number) {
  let prevented = false;
  return {
    key,
    keyCode,
    isComposing: false,
    get defaultPrevented() { return prevented; },
    preventDefault() { prevented = true; },
  } as unknown as KeyboardEvent;
}

describe('AndroidImeSession mirror', () => {
  it('mirrors the caret paragraph and selection into the surface', () => {
    const { surface } = setup(['첫 문단', '나는 끝'], { para: 1, offset: 3 });
    expect(surface.value).toBe('나는 끝');
    expect([surface.selectionStart, surface.selectionEnd]).toEqual([3, 3]);
  });

  it('does not rewrite the surface when it already matches', () => {
    const { surface, session } = setup(['abc'], { para: 0, offset: 1 });
    expect(session.syncFromDocument()).toBe(false);
    expect(surface.writes).toBe(0);
  });
});

describe('AndroidImeSession composition', () => {
  it('commits Gboard-style syllable compositions once each without rewriting the surface', () => {
    const { surface, session, text, history } = setup(['나는 끝'], { para: 0, offset: 3 });
    session.handleCompositionStart();
    for (const step of ['ㅎ', '하', '한']) {
      surface.edit(`나는 ${step}끝`, 3 + step.length);
      session.handleInput();
    }
    session.handleCompositionEnd();
    session.handleCompositionStart();
    for (const step of ['ㄱ', '그', '글']) {
      surface.edit(`나는 한${step}끝`, 5);
      session.handleInput();
    }
    session.handleCompositionEnd();
    expect(text()).toEqual(['나는 한글끝']);
    expect(history).toEqual(['compose:한', 'compose:글']);
    expect(surface.writes).toBe(0);
  });

  it('handles Samsung-style whole-word composition and a ghost input after commit', () => {
    const { surface, session, text, history } = setup(['ab'], { para: 0, offset: 1 });
    session.handleCompositionStart();
    for (const word of ['ㅎ', '한', '한구', '한국']) {
      surface.edit(`a${word}b`, 1 + word.length);
      session.handleInput();
    }
    session.handleCompositionEnd();
    session.handleInput();
    expect(text()).toEqual(['a한국b']);
    expect(history).toEqual(['compose:한국']);
  });

  it('re-anchors when the IME rewrites text before the composing region', () => {
    const { surface, session, text } = setup(['teh'], { para: 0, offset: 3 });
    session.handleCompositionStart();
    surface.edit('the', 3);
    session.handleInput();
    surface.edit('then', 4);
    session.handleInput();
    session.handleCompositionEnd();
    expect(text()).toEqual(['then']);
  });

  it('drops updates when upstream refuses to compose and restores the surface', () => {
    const { ih, surface, session, text } = setup(['abc'], { para: 0, offset: 3 });
    ih.refuseComposition = true;
    session.handleCompositionStart();
    surface.edit('abc한', 4);
    session.handleInput();
    session.handleCompositionEnd();
    expect(text()).toEqual(['abc']);
    expect(surface.value).toBe('abc');
  });

  it('does not insert composed text twice when a tap force-commits mid-composition', () => {
    const { surface, session, text } = setup(['ab'], { para: 0, offset: 2 });
    session.handleCompositionStart();
    surface.edit('ab한', 3);
    session.handleInput();
    session.forceCommit();
    surface.edit('ab한', 3);
    session.handleInput();
    session.handleCompositionEnd();
    expect(text()).toEqual(['ab한']);
  });
});

describe('AndroidImeSession native edits', () => {
  it('applies insertion, backspace and an autocorrect replacement', () => {
    const { surface, session, text, position } = setup(['hello wrol'], { para: 0, offset: 10 });
    surface.edit('hello wrold', 11);
    session.handleInput();
    surface.edit('hello world', 11);
    session.handleInput();
    // The corrected word ends at 11; the document caret follows the IME, not the insert point.
    expect(position().charOffset).toBe(11);
    surface.edit('hello worl', 10);
    session.handleInput();
    expect(text()).toEqual(['hello worl']);
    expect(surface.writes).toBe(0);
  });

  it('splits paragraphs for committed newlines and re-mirrors the new paragraph', () => {
    const { surface, session, text } = setup(['ab'], { para: 0, offset: 1 });
    surface.edit('ax\nyb', 4);
    session.handleInput();
    expect(text()).toEqual(['ax', 'yb']);
    expect(surface.value).toBe('yb');
    expect(surface.selectionStart).toBe(1);
  });

  it('mirrors an IME caret move into the document', () => {
    const { ih, surface, session, position, text } = setup(['hello'], { para: 0, offset: 5 });
    surface.edit('hello', 2);
    session.syncSelectionToDocument();
    expect(position().charOffset).toBe(2);
    expect(ih.updateCaret).toHaveBeenCalled();
    surface.edit('heXllo', 3);
    session.handleInput();
    expect(text()).toEqual(['heXllo']);
    expect(position().charOffset).toBe(3);
  });
});

describe('AndroidImeSession keys', () => {
  it('routes Enter and boundary deletes from beforeinput to the document', () => {
    const { surface, session, text } = setup(['ab', 'cd'], { para: 1, offset: 0 });
    const del = beforeInput('deleteContentBackward');
    session.handleBeforeInput(del);
    expect(del.preventDefault).toHaveBeenCalled();
    expect(text()).toEqual(['abcd']);
    expect(surface.value).toBe('abcd');
    expect(surface.selectionStart).toBe(2);
    const enter = beforeInput('insertParagraph');
    session.handleBeforeInput(enter);
    expect(text()).toEqual(['ab', 'cd']);
  });

  it('leaves in-text deletes to the textarea', () => {
    const { session, text } = setup(['abc'], { para: 0, offset: 2 });
    const del = beforeInput('deleteContentBackward');
    session.handleBeforeInput(del);
    expect(del.preventDefault).not.toHaveBeenCalled();
    expect(text()).toEqual(['abc']);
  });

  it('lets upstream handle hardware Enter and keeps the textarea from applying it', () => {
    const { surface, session, text } = setup(['abcd'], { para: 0, offset: 2 });
    const event = keyDown('Enter', 13);
    session.handleKeyDown(event);
    expect(event.defaultPrevented).toBe(true);
    expect(text()).toEqual(['ab', 'cd']);
    expect(surface.value).toBe('cd');
  });

  it('clears a navigation key upstream queued outside composition', () => {
    const { ih, session } = setup(['abc'], { para: 0, offset: 1 });
    ih.onKeyDownBound = function onKeyDown() { ih._pendingNavAfterIME = { key: 'Enter' }; };
    session.handleKeyDown(keyDown('Unidentified', 229));
    expect(ih._pendingNavAfterIME).toBeNull();
  });

  it('commits an active composition before an Enter from beforeinput', () => {
    const { surface, session, text, history } = setup(['ab'], { para: 0, offset: 2 });
    session.handleCompositionStart();
    surface.edit('ab한', 3);
    session.handleInput();
    session.handleBeforeInput(beforeInput('insertLineBreak'));
    expect(text()).toEqual(['ab한', '']);
    expect(history).toEqual(['compose:한', 'split']);
  });
});
