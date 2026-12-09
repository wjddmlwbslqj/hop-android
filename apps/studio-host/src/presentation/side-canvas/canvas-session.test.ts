import { describe, expect, it } from 'vitest';
import { MAX_CANVAS_ELEMENTS } from './canvas-deck';
import { newShape, newTextBox } from './canvas-elements';
import { CanvasSession } from './canvas-session';

function session() {
  return CanvasSession.blank('wide');
}

describe('canvas session', () => {
  it('starts clean, empty and without undo', () => {
    const s = session();
    expect(s.isEmpty()).toBe(true);
    expect(s.isDirty()).toBe(false);
    expect(s.canUndo()).toBe(false);
    expect(s.canRedo()).toBe(false);
    expect(s.ratioId).toBe('wide');
    expect(s.background).toBe('white');
  });

  it('adds, selects, marks dirty and undoes/redoes with its own history', () => {
    const s = session();
    const shape = newShape('rect', s.size);
    expect(s.add(shape)).toBe(true);
    expect(s.selectedId).toBe(shape.id);
    expect(s.isDirty()).toBe(true);
    expect(s.canUndo()).toBe(true);
    expect(s.undo()).toBe(true);
    expect(s.elements).toHaveLength(0);
    expect(s.selectedId).toBeNull();
    expect(s.isDirty()).toBe(false);
    expect(s.redo()).toBe(true);
    expect(s.elements).toHaveLength(1);
    expect(s.undo()).toBe(true);
    expect(s.undo()).toBe(false);
  });

  it('a new edit clears redo', () => {
    const s = session();
    s.add(newShape('rect', s.size));
    s.undo();
    s.add(newShape('ellipse', s.size));
    expect(s.canRedo()).toBe(false);
  });

  it('refuses to exceed the element cap', () => {
    const s = session();
    for (let i = 0; i < MAX_CANVAS_ELEMENTS; i += 1) expect(s.add(newShape('rect', s.size))).toBe(true);
    expect(s.canAdd()).toBe(false);
    expect(s.add(newShape('rect', s.size))).toBe(false);
    expect(s.elements).toHaveLength(MAX_CANVAS_ELEMENTS);
  });

  it('deletes the selection as ONE undo step and ignores empty selections', () => {
    const s = session();
    expect(s.deleteSelected()).toBe(false);
    const a = newShape('rect', s.size);
    s.add(a);
    s.select(a.id);
    expect(s.deleteSelected()).toBe(true);
    expect(s.elements).toHaveLength(0);
    expect(s.undo()).toBe(true);
    expect(s.elements).toHaveLength(1);
  });

  it('select ignores unknown ids', () => {
    const s = session();
    s.select('nope');
    expect(s.selectedId).toBeNull();
  });

  it('reorders only when the order changes', () => {
    const s = session();
    const a = newShape('rect', s.size);
    const b = newShape('ellipse', s.size);
    s.add(a);
    s.add(b);
    s.select(b.id);
    expect(s.reorder('front')).toBe(false);
    expect(s.reorder('back')).toBe(true);
    expect(s.elements.find((e) => e.id === b.id)!.zIndex).toBeLessThan(s.elements.find((e) => e.id === a.id)!.zIndex);
    s.select(null);
    expect(s.reorder('front')).toBe(false);
  });

  it('switches ratio (idempotent) and records one undo step with the content fitted', () => {
    const s = session();
    const shape = newShape('rect', s.size);
    s.add(shape);
    shape.x = 540;
    shape.y = 290;
    expect(s.setRatio('wide')).toBe(false);
    expect(s.setRatio('banner')).toBe(true);
    expect(s.size).toEqual({ w: 660, h: 220 });
    expect(s.ratioId).toBe('banner');
    expect(shape.y + shape.h).toBeLessThanOrEqual(220);
    expect(s.setRatio('banner')).toBe(false);
    expect(s.undo()).toBe(true);
    expect(s.size).toEqual({ w: 640, h: 360 });
    expect(s.ratioId).toBe('wide');
  });

  it('switches background as an undoable step', () => {
    const s = session();
    expect(s.setBackground('white')).toBe(false);
    expect(s.setBackground('transparent')).toBe(true);
    expect(s.isDirty()).toBe(true);
    s.undo();
    expect(s.background).toBe('white');
  });

  it('snapshots around canvas-driven edits (drag) and clamps strays', () => {
    const s = session();
    const shape = newShape('rect', s.size);
    s.add(shape);
    const originalX = shape.x;
    s.beforeMutate();
    s.elements[0].x = -5000;
    s.afterMutate();
    expect(s.elements[0].x).toBeGreaterThan(-5000);
    s.undo();
    expect(s.elements[0].x).toBe(originalX);
  });

  it('edit() records nothing when the change reports false', () => {
    const s = session();
    expect(s.edit(() => false)).toBe(false);
    expect(s.canUndo()).toBe(false);
  });

  it('nudges the selection', () => {
    const s = session();
    const t = newTextBox(s.size, 'a');
    s.add(t);
    const x = t.x;
    expect(s.nudge(4, 0)).toBe(true);
    expect(s.elements[0].x).toBe(x + 4);
    s.select(null);
    expect(s.nudge(1, 1)).toBe(false);
  });

  it('markClean resets the dirty baseline', () => {
    const s = session();
    s.add(newShape('rect', s.size));
    expect(s.isDirty()).toBe(true);
    s.markClean();
    expect(s.isDirty()).toBe(false);
    s.undo();
    expect(s.isDirty()).toBe(true);
  });

  it('survives rapid repeated operations', () => {
    const s = session();
    for (let i = 0; i < 100; i += 1) {
      s.add(newShape('rect', s.size));
      if (i % 3 === 0) s.undo();
      if (i % 5 === 0) s.redo();
      if (i % 7 === 0) s.deleteSelected();
    }
    expect(s.elements.length).toBeLessThanOrEqual(MAX_CANVAS_ELEMENTS);
  });
});
