import { describe, expect, it } from 'vitest';
import { interpretCanvasKey, type CanvasKeyContext } from './canvas-key-map';

const idle: CanvasKeyContext = { typing: false, control: false };
const typing: CanvasKeyContext = { typing: true, control: false };
const onButton: CanvasKeyContext = { typing: false, control: true };

describe('interpretCanvasKey', () => {
  it('maps Delete and Backspace to delete (the document never sees them)', () => {
    expect(interpretCanvasKey({ key: 'Delete' }, idle)).toEqual({ type: 'delete' });
    expect(interpretCanvasKey({ key: 'Backspace' }, idle)).toEqual({ type: 'delete' });
    expect(interpretCanvasKey({ key: 'Delete' }, onButton)).toEqual({ type: 'delete' });
  });

  it('maps undo / redo for Ctrl and Cmd, upper and lower case', () => {
    expect(interpretCanvasKey({ key: 'z', ctrlKey: true }, idle)).toEqual({ type: 'undo' });
    expect(interpretCanvasKey({ key: 'Z', metaKey: true }, idle)).toEqual({ type: 'undo' });
    expect(interpretCanvasKey({ key: 'z', ctrlKey: true, shiftKey: true }, idle)).toEqual({ type: 'redo' });
    expect(interpretCanvasKey({ key: 'Z', ctrlKey: true, shiftKey: true }, idle)).toEqual({ type: 'redo' });
    expect(interpretCanvasKey({ key: 'y', ctrlKey: true }, idle)).toEqual({ type: 'redo' });
  });

  it('lets text fields keep their own undo and delete', () => {
    expect(interpretCanvasKey({ key: 'z', ctrlKey: true }, typing)).toBeNull();
    expect(interpretCanvasKey({ key: 'Delete' }, typing)).toBeNull();
    expect(interpretCanvasKey({ key: 'Backspace' }, typing)).toBeNull();
    expect(interpretCanvasKey({ key: 'ArrowLeft' }, typing)).toBeNull();
  });

  it('applies on Ctrl+Enter even while typing', () => {
    expect(interpretCanvasKey({ key: 'Enter', ctrlKey: true }, typing)).toEqual({ type: 'apply' });
    expect(interpretCanvasKey({ key: 'Enter', metaKey: true }, idle)).toEqual({ type: 'apply' });
    expect(interpretCanvasKey({ key: 'Enter' }, typing)).toBeNull();
  });

  it('maps Escape, Enter and F2', () => {
    expect(interpretCanvasKey({ key: 'Escape' }, idle)).toEqual({ type: 'escape' });
    expect(interpretCanvasKey({ key: 'Enter' }, idle)).toEqual({ type: 'edit' });
    expect(interpretCanvasKey({ key: 'F2' }, idle)).toEqual({ type: 'edit' });
  });

  it('leaves Enter and arrows to a focused button', () => {
    expect(interpretCanvasKey({ key: 'Enter' }, onButton)).toBeNull();
    expect(interpretCanvasKey({ key: 'ArrowLeft' }, onButton)).toBeNull();
  });

  it('nudges by 1 and by 10 with Shift', () => {
    expect(interpretCanvasKey({ key: 'ArrowLeft' }, idle)).toEqual({ type: 'nudge', dx: -1, dy: 0 });
    expect(interpretCanvasKey({ key: 'ArrowDown' }, idle)).toEqual({ type: 'nudge', dx: 0, dy: 1 });
    expect(interpretCanvasKey({ key: 'ArrowUp', shiftKey: true }, idle)).toEqual({ type: 'nudge', dx: 0, dy: -10 });
    expect(interpretCanvasKey({ key: 'ArrowRight', shiftKey: true }, idle)).toEqual({ type: 'nudge', dx: 10, dy: 0 });
  });

  it('swallows page-level modifier shortcuts so they never reach the document', () => {
    for (const key of ['a', 'c', 'x', 'v', 'd']) {
      expect(interpretCanvasKey({ key, ctrlKey: true }, idle)).toEqual({ type: 'swallow' });
    }
    expect(interpretCanvasKey({ key: 'q', ctrlKey: true }, idle)).toBeNull();
  });

  it('ignores Alt chords and ordinary typing keys', () => {
    expect(interpretCanvasKey({ key: 'Delete', altKey: true }, idle)).toBeNull();
    expect(interpretCanvasKey({ key: 'ArrowLeft', altKey: true }, idle)).toBeNull();
    expect(interpretCanvasKey({ key: 'a' }, idle)).toBeNull();
    expect(interpretCanvasKey({ key: 'ㅁ' }, idle)).toBeNull();
    expect(interpretCanvasKey({ key: 'Process' }, idle)).toBeNull();
  });
});
