import { describe, expect, it } from 'vitest';
import { createBatchTimer } from './batch-timer';

/** Deterministic clock + timer queue. */
function fakeClock() {
  let now = 0;
  let next = 1;
  const timers = new Map<number, { at: number; fn: () => void }>();
  const advance = (ms: number) => {
    const end = now + ms;
    for (;;) {
      const due = [...timers.entries()].filter(([, t]) => t.at <= end).sort((a, b) => a[1].at - b[1].at)[0];
      if (!due) break;
      timers.delete(due[0]);
      now = due[1].at;
      due[1].fn();
    }
    now = end;
  };
  return {
    now: () => now,
    setTimer: (fn: () => void, ms: number) => { const id = next++; timers.set(id, { at: now + ms, fn }); return id; },
    clearTimer: (h: unknown) => { timers.delete(h as number); },
    advance,
    pending: () => timers.size,
  };
}

describe('createBatchTimer', () => {
  it('runs once, delayMs after the last schedule call (one batch per burst)', () => {
    const clock = fakeClock();
    let runs = 0;
    const timer = createBatchTimer(() => { runs += 1; }, { delayMs: 400, maxWaitMs: 2000, ...clock });
    timer.schedule();
    clock.advance(300);
    timer.schedule();
    clock.advance(300);
    timer.schedule();
    clock.advance(399);
    expect(runs).toBe(0);
    clock.advance(1);
    expect(runs).toBe(1);
    expect(timer.isScheduled()).toBe(false);
    clock.advance(5000);
    expect(runs).toBe(1);
  });

  it('never waits longer than maxWaitMs after the first call of a burst', () => {
    const clock = fakeClock();
    let runs = 0;
    const timer = createBatchTimer(() => { runs += 1; }, { delayMs: 400, maxWaitMs: 1000, ...clock });
    for (let i = 0; i < 10; i += 1) {
      timer.schedule();
      clock.advance(300);
    }
    // the first burst is cut at 1000 (maxWait), the second at 2200; the third is still pending at 3000
    expect(runs).toBe(2);
    expect(timer.isScheduled()).toBe(true);
    timer.flush();
    expect(runs).toBe(3);
  });

  it('flush runs a scheduled batch immediately and is a no-op otherwise', () => {
    const clock = fakeClock();
    let runs = 0;
    const timer = createBatchTimer(() => { runs += 1; }, { delayMs: 400, maxWaitMs: 2000, ...clock });
    timer.flush();
    expect(runs).toBe(0);
    timer.schedule();
    timer.flush();
    expect(runs).toBe(1);
    expect(clock.pending()).toBe(0);
    timer.flush();
    expect(runs).toBe(1);
  });

  it('cancel drops the batch', () => {
    const clock = fakeClock();
    let runs = 0;
    const timer = createBatchTimer(() => { runs += 1; }, { delayMs: 100, maxWaitMs: 500, ...clock });
    timer.schedule();
    timer.cancel();
    clock.advance(1000);
    expect(runs).toBe(0);
    expect(timer.isScheduled()).toBe(false);
  });

  it('defers while shouldDefer() is true (IME composition) without losing the batch', () => {
    const clock = fakeClock();
    let runs = 0;
    let composing = true;
    const timer = createBatchTimer(() => { runs += 1; }, { delayMs: 100, maxWaitMs: 300, shouldDefer: () => composing, ...clock });
    timer.schedule();
    clock.advance(2000);
    expect(runs).toBe(0);
    expect(timer.isScheduled()).toBe(true);
    composing = false;
    clock.advance(100);
    expect(runs).toBe(1);
  });

  it('a run may schedule the next batch', () => {
    const clock = fakeClock();
    let runs = 0;
    const timer = createBatchTimer(() => { runs += 1; if (runs === 1) timer.schedule(); }, { delayMs: 50, maxWaitMs: 500, ...clock });
    timer.schedule();
    clock.advance(50);
    expect(runs).toBe(1);
    clock.advance(50);
    expect(runs).toBe(2);
  });
});
