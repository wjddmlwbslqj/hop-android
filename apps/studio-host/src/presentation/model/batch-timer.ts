/**
 * Trailing debounce with a maximum wait, used to batch outline edits into ONE history step (pure; clock and timer are
 * injectable so it is testable without a DOM).
 *
 *  - `schedule()` (re)starts the quiet-period timer; the batch runs `delayMs` after the LAST schedule call, but never
 *    later than `maxWaitMs` after the FIRST call of the burst (so a very long typing session still reaches the deck).
 *  - `shouldDefer()` (IME composition running) postpones the run by another `delayMs` without counting against the max wait.
 *  - `flush()` runs a scheduled batch immediately (blur, undo, close); it is a no-op when nothing is scheduled.
 */
export interface BatchTimerOptions {
  delayMs: number;
  maxWaitMs: number;
  shouldDefer?: () => boolean;
  now?: () => number;
  setTimer?: (fn: () => void, ms: number) => unknown;
  clearTimer?: (handle: unknown) => void;
}

export interface BatchTimer {
  schedule(): void;
  flush(): void;
  cancel(): void;
  isScheduled(): boolean;
}

export function createBatchTimer(run: () => void, options: BatchTimerOptions): BatchTimer {
  const now = options.now ?? (() => Date.now());
  const setTimer = options.setTimer ?? ((fn, ms) => setTimeout(fn, ms));
  const clearTimer = options.clearTimer ?? ((handle) => clearTimeout(handle as ReturnType<typeof setTimeout>));
  let handle: unknown = null;
  let scheduled = false;
  let burstStart = 0;

  const stop = () => {
    if (handle !== null) clearTimer(handle);
    handle = null;
  };
  const execute = () => {
    stop();
    if (!scheduled) return;
    scheduled = false;
    run();
  };
  const arm = (ms: number) => {
    stop();
    handle = setTimer(() => {
      handle = null;
      if (options.shouldDefer?.()) {
        arm(options.delayMs);
        return;
      }
      execute();
    }, Math.max(0, ms));
  };

  return {
    schedule() {
      const t = now();
      if (!scheduled) {
        scheduled = true;
        burstStart = t;
      }
      arm(Math.min(options.delayMs, Math.max(0, burstStart + options.maxWaitMs - t)));
    },
    flush: execute,
    cancel() {
      stop();
      scheduled = false;
    },
    isScheduled: () => scheduled,
  };
}
