/**
 * Decides when a stream of small edits (typing into the speaker notes) starts a NEW undo step (pure, injectable clock).
 *
 * One history step per focus session or per idle gap, whichever comes first:
 *  - the first edit after `end()` (blur, undo/redo, deck replaced, ...) starts a step;
 *  - an edit on a different `key` (another slide) starts a step;
 *  - an edit more than `idleMs` after the previous one starts a step;
 *  - while an IME composition is in progress (`hold(true)`) the idle rule is suspended so one composition is one step.
 */
export interface EditCoalescer {
  /** true when the caller must push a history snapshot BEFORE applying this edit */
  shouldPush(nowMs: number, key: string): boolean;
  /** close the current step (focus lost, history moved, document replaced) */
  end(): void;
  /** suspend/resume the idle rule (IME composition) */
  hold(on: boolean, nowMs?: number): void;
}

export const NOTES_COALESCE_IDLE_MS = 800;

export function createEditCoalescer(idleMs = NOTES_COALESCE_IDLE_MS): EditCoalescer {
  let open = false;
  let lastKey = '';
  let lastAt = 0;
  let holding = false;

  return {
    shouldPush(nowMs, key) {
      const idle = !holding && nowMs - lastAt > idleMs;
      const push = !open || key !== lastKey || idle;
      open = true;
      lastKey = key;
      lastAt = nowMs;
      return push;
    },
    end() {
      open = false;
      holding = false;
    },
    hold(on, nowMs) {
      holding = on;
      if (!on && nowMs !== undefined) lastAt = nowMs;
    },
  };
}
