import { describe, expect, it } from 'vitest';
import {
  breakRowAtNewlines,
  isComposingOutlineKey,
  pasteIntoOutline,
  resolveOutlineKey,
  splitOutlineLines,
  type OutlineCaret,
  type OutlineKeyAction,
  type OutlineKeyEvent,
} from './outline-keys';
import type { OutlineRow } from './slide-outline-model';

let n = 0;
const key = (): string => `k${(n += 1)}`;
const row = (kind: OutlineRow['kind'], level: number, text: string, slideId: string | null = null): OutlineRow => ({ key: `r:${text}`, kind, level, text, slideId });
const T = (text: string, id: string | null = null): OutlineRow => row('title', 0, text, id);
const B = (text: string, level = 1): OutlineRow => row('bullet', level, text);
const shape = (rows: readonly OutlineRow[]): string[] => rows.map((r) => `${r.kind === 'title' ? 'T' : 'B'}${r.level}:${r.text}`);
const at = (start: number, end = start, length = 99, singleLine = true): OutlineCaret => ({ start, end, length, singleLine });
const press = (rows: OutlineRow[], index: number, e: OutlineKeyEvent, caret: OutlineCaret = at(0)): OutlineKeyAction => resolveOutlineKey(rows, index, e, caret, key);
const editOf = (a: OutlineKeyAction) => {
  if (a.type !== 'edit') throw new Error(`expected edit, got ${a.type}`);
  return a;
};

describe('IME and modifier safety', () => {
  it('never interprets a composing key event', () => {
    const rows = [T('A'), B('x')];
    for (const e of [{ key: 'Enter', isComposing: true }, { key: 'Tab', keyCode: 229 }, { key: 'Backspace', isComposing: true }]) {
      expect(press(rows, 1, e).type).toBe('pass');
    }
    expect(isComposingOutlineKey({ isComposing: false, keyCode: 13 })).toBe(false);
    expect(isComposingOutlineKey({ keyCode: 229 })).toBe(true);
  });

  it('passes unknown keys, ctrl/meta shortcuts that are native (copy/paste/select all) and unknown rows', () => {
    const rows = [T('A'), B('x')];
    expect(press(rows, 1, { key: 'a' }).type).toBe('pass');
    expect(press(rows, 1, { key: 'c', ctrlKey: true }).type).toBe('pass');
    expect(press(rows, 1, { key: 'v', metaKey: true }).type).toBe('pass');
    expect(press(rows, 7, { key: 'Enter' }).type).toBe('pass');
    expect(press(rows, 1, { key: 'ArrowLeft' }).type).toBe('pass');
  });

  it('routes Ctrl/Cmd+Z, Shift+Z and Y to the deck history (case-insensitive)', () => {
    const rows = [T('A')];
    expect(press(rows, 0, { key: 'z', ctrlKey: true }).type).toBe('undo');
    expect(press(rows, 0, { key: 'Z', metaKey: true }).type).toBe('undo');
    expect(press(rows, 0, { key: 'Z', ctrlKey: true, shiftKey: true }).type).toBe('redo');
    expect(press(rows, 0, { key: 'y', ctrlKey: true }).type).toBe('redo');
    expect(press(rows, 0, { key: 'z', ctrlKey: true, altKey: true }).type).toBe('pass');
  });

  it('Escape leaves the list', () => {
    expect(press([T('A')], 0, { key: 'Escape' }).type).toBe('leave');
  });
});

describe('Enter', () => {
  it('splits at the caret and puts the caret at the start of the new row', () => {
    const a = editOf(press([T('A'), B('앞뒤')], 1, { key: 'Enter' }, at(1, 1, 2)));
    expect(shape(a.edit.rows)).toEqual(['T0:A', 'B1:앞', 'B1:뒤']);
    expect(a.edit.focus).toBe(2);
    expect(a.caret).toBe(0);
  });

  it('replaces a selection by the line break', () => {
    const a = editOf(press([T('A'), B('abcdef')], 1, { key: 'Enter' }, at(2, 4, 6)));
    expect(shape(a.edit.rows)).toEqual(['T0:A', 'B1:ab', 'B1:ef']);
  });

  it('on a title creates a new slide row after the slide, on an empty bullet it outdents', () => {
    const rows = [T('A', 's1'), B('a1'), T('B', 's2')];
    const t = editOf(press(rows, 0, { key: 'Enter' }, at(1, 1, 1)));
    expect(shape(t.edit.rows)).toEqual(['T0:A', 'B1:a1', 'T0:', 'T0:B']);
    expect(t.edit.focus).toBe(2);
    const e = editOf(press([T('A'), B('x'), B('', 2)], 2, { key: 'Enter' }));
    expect(e.edit.rows[2].level).toBe(1);
    expect(e.caret).toBe('start');
  });

  it('Shift+Enter behaves like Enter (rows are single paragraphs)', () => {
    expect(press([T('A'), B('x')], 1, { key: 'Enter', shiftKey: true }, at(1)).type).toBe('edit');
  });
});

describe('Tab / Shift+Tab / Alt+arrows', () => {
  it('indents a bullet below a sibling and keeps the caret', () => {
    const a = editOf(press([T('A'), B('a1'), B('a2')], 2, { key: 'Tab' }));
    expect(shape(a.edit.rows)).toEqual(['T0:A', 'B1:a1', 'B2:a2']);
    expect(a.caret).toBe('keep');
  });

  it('is trapped even when nothing changes (first bullet cannot be indented)', () => {
    const a = editOf(press([T('A'), B('a1')], 1, { key: 'Tab' }));
    expect(a.edit.changed).toBe(false);
  });

  it('outdents level 2 and promotes level 1 into a new slide', () => {
    const a = editOf(press([T('A'), B('a1'), B('a1x', 2)], 2, { key: 'Tab', shiftKey: true }));
    expect(a.edit.rows[2].level).toBe(1);
    const b = editOf(press([T('A'), B('a1')], 1, { key: 'Tab', shiftKey: true }));
    expect(shape(b.edit.rows)).toEqual(['T0:A', 'T0:a1']);
  });

  it('moves a block with Alt+Up / Alt+Down and a slide when the row is a title', () => {
    const rows = [T('A'), B('a1'), B('a2')];
    const up = editOf(press(rows, 2, { key: 'ArrowUp', altKey: true }));
    expect(shape(up.edit.rows)).toEqual(['T0:A', 'B1:a2', 'B1:a1']);
    expect(up.edit.focus).toBe(1);
    const down = editOf(press([T('A'), B('a1'), T('B'), B('b1')], 0, { key: 'ArrowDown', altKey: true }));
    expect(shape(down.edit.rows)).toEqual(['T0:B', 'B1:b1', 'T0:A', 'B1:a1']);
  });

  it('ignores Alt+Shift+arrow and other Alt combos', () => {
    expect(press([T('A'), B('x')], 1, { key: 'ArrowUp', altKey: true, shiftKey: true }).type).toBe('pass');
    expect(press([T('A'), B('x')], 1, { key: 'f', altKey: true }).type).toBe('pass');
  });
});

describe('Backspace / Delete', () => {
  it('removes an empty bullet and puts the caret at the end of the row above', () => {
    const a = editOf(press([T('A'), B('a1'), B('')], 2, { key: 'Backspace' }));
    expect(shape(a.edit.rows)).toEqual(['T0:A', 'B1:a1']);
    expect(a.edit.focus).toBe(1);
    expect(a.caret).toBe('end');
  });

  it('removes an empty title (not the first one) and joins its bullets into the previous slide', () => {
    const a = editOf(press([T('A'), B('a1'), T(''), B('b1')], 2, { key: 'Backspace' }));
    expect(shape(a.edit.rows)).toEqual(['T0:A', 'B1:a1', 'B1:b1']);
  });

  it('passes on the first title row, on a selection and in the middle of text', () => {
    expect(press([T('')], 0, { key: 'Backspace' }).type).toBe('pass');
    expect(press([T('A'), B('abc')], 1, { key: 'Backspace' }, at(1, 3, 3)).type).toBe('pass');
    expect(press([T('A'), B('abc')], 1, { key: 'Backspace' }, at(2, 2, 3)).type).toBe('pass');
  });

  it('caret at 0 of a deeper bullet outdents, of a level-1 bullet merges into the bullet above', () => {
    const deeper = editOf(press([T('A'), B('a1'), B('a1x', 2)], 2, { key: 'Backspace' }, at(0, 0, 3)));
    expect(deeper.edit.rows[2].level).toBe(1);
    const merged = editOf(press([T('A'), B('foo'), B('bar')], 2, { key: 'Backspace' }, at(0, 0, 3)));
    expect(shape(merged.edit.rows)).toEqual(['T0:A', 'B1:foobar']);
    expect(merged.edit.focus).toBe(1);
    expect(merged.caret).toBe(3);
  });

  it('does not merge a first bullet into a title or a title into anything', () => {
    expect(press([T('A'), B('x')], 1, { key: 'Backspace' }, at(0, 0, 1)).type).toBe('pass');
    expect(press([T('A'), B('a'), T('B')], 2, { key: 'Backspace' }, at(0, 0, 1)).type).toBe('pass');
  });

  it('Delete only acts on an empty row', () => {
    expect(editOf(press([T('A'), B('')], 1, { key: 'Delete' })).edit.rows).toHaveLength(1);
    expect(press([T('A'), B('x')], 1, { key: 'Delete' }, at(1, 1, 1)).type).toBe('pass');
  });
});

describe('Up / Down between rows', () => {
  const rows = [T('A'), B('one'), B('two')];
  it('moves the focus on single-line rows and keeps the column', () => {
    expect(press(rows, 1, { key: 'ArrowDown' }, at(2, 2, 3))).toEqual({ type: 'focus', index: 2, caret: 2 });
    expect(press(rows, 1, { key: 'ArrowUp' }, at(2, 2, 3))).toEqual({ type: 'focus', index: 0, caret: 2 });
  });

  it('on wrapped rows only at the first / last caret position', () => {
    expect(press(rows, 1, { key: 'ArrowDown' }, at(1, 1, 3, false)).type).toBe('pass');
    expect(press(rows, 1, { key: 'ArrowDown' }, at(3, 3, 3, false)).type).toBe('focus');
    expect(press(rows, 1, { key: 'ArrowUp' }, at(1, 1, 3, false)).type).toBe('pass');
    expect(press(rows, 1, { key: 'ArrowUp' }, at(0, 0, 3, false)).type).toBe('focus');
  });

  it('passes at the list edges and with Shift', () => {
    expect(press(rows, 0, { key: 'ArrowUp' }).type).toBe('pass');
    expect(press(rows, 2, { key: 'ArrowDown' }).type).toBe('pass');
    expect(press(rows, 1, { key: 'ArrowDown', shiftKey: true }).type).toBe('pass');
  });
});

describe('paste / newline handling', () => {
  it('splits lines (CRLF, CR, trailing newline)', () => {
    expect(splitOutlineLines('a\r\nb\rc\n')).toEqual(['a', 'b', 'c']);
    expect(splitOutlineLines('solo')).toEqual(['solo']);
    expect(splitOutlineLines('a\n\nb')).toEqual(['a', '', 'b']);
  });

  it('returns null for a single line (native paste)', () => {
    expect(pasteIntoOutline([T('A'), B('x')], 1, at(1), 'one line', key)).toBeNull();
  });

  it('joins the first line to the head, the last line to the tail and inserts siblings between', () => {
    const res = pasteIntoOutline([T('A'), B('abXYcd')], 1, at(2, 4), 'one\ntwo\nthree', key);
    expect(res).not.toBeNull();
    expect(shape(res!.edit.rows)).toEqual(['T0:A', 'B1:abone', 'B1:two', 'B1:threecd']);
    expect(res!.edit.focus).toBe(3);
    expect(res!.caret).toBe(5);
    expect(res!.edit.rows.slice(2).every((r) => r.slideId === null)).toBe(true);
  });

  it('pasting several lines into a title creates new slides after the slide', () => {
    const res = pasteIntoOutline([T('A', 's1'), B('a1'), T('B', 's2')], 0, at(1), 'x\ny\nz', key);
    expect(shape(res!.edit.rows)).toEqual(['T0:Ax', 'B1:a1', 'T0:y', 'T0:z', 'T0:B']);
    expect(res!.edit.focus).toBe(3);
  });

  it('survives hostile input: empty text, only newlines, huge line counts', () => {
    expect(pasteIntoOutline([T('A')], 0, at(0), '', key)).toBeNull();
    expect(pasteIntoOutline([T('A'), B('x')], 1, at(1), '\n\n', key)).toBeNull(); // trailing empty lines are dropped
    const huge = pasteIntoOutline([T('A'), B('x')], 1, at(1), Array.from({ length: 5000 }, (_, i) => `l${i}`).join('\n'), key);
    expect(huge!.edit.rows).toHaveLength(2 + 4999);
  });
});

describe('breakRowAtNewlines (newline inserted by a soft keyboard or drop)', () => {
  it('returns null when the value has no line break', () => {
    expect(breakRowAtNewlines([T('A'), B('x')], 1, 'plain', key)).toBeNull();
  });

  it('acts like Enter: the text after the break becomes a new sibling row, the caret goes to its start', () => {
    const res = breakRowAtNewlines([T('A'), B('abcd')], 1, 'ab\ncd', key);
    expect(shape(res!.edit.rows)).toEqual(['T0:A', 'B1:ab', 'B1:cd']);
    expect(res!.edit.focus).toBe(2);
    expect(res!.caret).toBe(0);
  });

  it('keeps empty lines (Enter at the end, double Enter) and handles CRLF', () => {
    const end = breakRowAtNewlines([T('A'), B('ab')], 1, 'ab\r\n', key);
    expect(shape(end!.edit.rows)).toEqual(['T0:A', 'B1:ab', 'B1:']);
    const dbl = breakRowAtNewlines([T('A'), B('ab')], 1, 'ab\n\n', key);
    expect(shape(dbl!.edit.rows)).toEqual(['T0:A', 'B1:ab', 'B1:', 'B1:']);
  });

  it('a title row splits into new slides', () => {
    const res = breakRowAtNewlines([T('A', 's1'), B('x')], 0, 'A\nB', key);
    expect(shape(res!.edit.rows)).toEqual(['T0:A', 'B1:x', 'T0:B']);
  });
});
