/**
 * Dirty tracking for snapshot based undo/redo (pure, no DOM).
 *
 * Every mutation gets a fresh "version" number. The tracker mirrors the undo/redo stacks of `DeckHistory` with those
 * numbers, so undoing back to the saved version makes the deck clean again, and a version that fell off the capped
 * stack can never be reached (stays dirty). Callers must only call `undo()`/`redo()` when the paired history
 * actually moved.
 */
export interface DirtyTracker {
  /** a mutation is about to be applied (paired with `DeckHistory.push`) */
  recordMutation(): void;
  undo(): void;
  redo(): void;
  /** the current content was saved/loaded */
  markClean(): void;
  /** the current content differs from what was saved even though no history step exists (e.g. generated deck) */
  markDirty(): void;
  /** new document: clean and no history */
  reset(): void;
  isDirty(): boolean;
}

export function createDirtyTracker(maxEntries = 60): DirtyTracker {
  let counter = 0;
  let current = 0;
  let saved = 0;
  let undoVersions: number[] = [];
  let redoVersions: number[] = [];

  return {
    recordMutation() {
      undoVersions.push(current);
      if (undoVersions.length > maxEntries) undoVersions.shift();
      redoVersions = [];
      counter += 1;
      current = counter;
    },
    undo() {
      const prev = undoVersions.pop();
      if (prev === undefined) return;
      redoVersions.push(current);
      current = prev;
    },
    redo() {
      const next = redoVersions.pop();
      if (next === undefined) return;
      undoVersions.push(current);
      current = next;
    },
    markClean() {
      saved = current;
    },
    markDirty() {
      counter += 1;
      current = counter;
    },
    reset() {
      undoVersions = [];
      redoVersions = [];
      counter += 1;
      current = counter;
      saved = current;
    },
    isDirty: () => current !== saved,
  };
}
