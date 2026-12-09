import { describe, expect, it } from 'vitest';
import { createDirtyTracker } from './dirty-tracker';

describe('createDirtyTracker', () => {
  it('starts clean and becomes dirty on the first mutation', () => {
    const d = createDirtyTracker();
    expect(d.isDirty()).toBe(false);
    d.recordMutation();
    expect(d.isDirty()).toBe(true);
  });

  it('undoing back to the saved state is clean again, redo is dirty again', () => {
    const d = createDirtyTracker();
    d.recordMutation();
    d.recordMutation();
    d.undo();
    expect(d.isDirty()).toBe(true);
    d.undo();
    expect(d.isDirty()).toBe(false);
    d.redo();
    expect(d.isDirty()).toBe(true);
    d.redo();
    expect(d.isDirty()).toBe(true);
  });

  it('markClean pins the current version: undo past it is dirty, redo back to it is clean', () => {
    const d = createDirtyTracker();
    d.recordMutation();
    d.markClean();
    expect(d.isDirty()).toBe(false);
    d.recordMutation();
    expect(d.isDirty()).toBe(true);
    d.undo();
    expect(d.isDirty()).toBe(false);
    d.undo();
    expect(d.isDirty()).toBe(true);
    d.redo();
    expect(d.isDirty()).toBe(false);
  });

  it('a new mutation after undo discards the redo branch', () => {
    const d = createDirtyTracker();
    d.recordMutation();
    d.markClean();
    d.undo();
    d.recordMutation(); // branch: never equals the saved version again
    d.redo(); // nothing to redo
    expect(d.isDirty()).toBe(true);
    d.undo();
    d.undo(); // below the start: no-op
    expect(d.isDirty()).toBe(true);
  });

  it('a saved version that fell off the capped history can never be reached again', () => {
    const d = createDirtyTracker(2);
    d.markClean(); // saved = initial version
    d.recordMutation();
    d.recordMutation();
    d.recordMutation(); // initial version dropped from the stack (cap 2)
    d.undo();
    d.undo();
    d.undo(); // third undo: stack is empty, stays on the oldest reachable version
    expect(d.isDirty()).toBe(true);
  });

  it('markDirty flags content without a history step; reset starts a clean document', () => {
    const d = createDirtyTracker();
    d.markDirty();
    expect(d.isDirty()).toBe(true);
    d.reset();
    expect(d.isDirty()).toBe(false);
    d.recordMutation();
    d.reset();
    d.undo(); // stack was cleared
    expect(d.isDirty()).toBe(false);
  });

  it('undo/redo with empty stacks do nothing', () => {
    const d = createDirtyTracker();
    d.undo();
    d.redo();
    expect(d.isDirty()).toBe(false);
  });
});
