import { describe, expect, it } from 'vitest';
import { createEditCoalescer, NOTES_COALESCE_IDLE_MS } from './edit-coalescer';

describe('createEditCoalescer', () => {
  it('the first edit starts a step, quick follow-ups join it', () => {
    const c = createEditCoalescer();
    expect(c.shouldPush(1000, 's1')).toBe(true);
    expect(c.shouldPush(1020, 's1')).toBe(false);
    expect(c.shouldPush(1500, 's1')).toBe(false);
  });

  it('an idle gap longer than the limit starts a new step (gap is measured from the previous edit)', () => {
    const c = createEditCoalescer();
    c.shouldPush(0, 's1');
    expect(c.shouldPush(NOTES_COALESCE_IDLE_MS, 's1')).toBe(false); // exactly at the limit still joins
    expect(c.shouldPush(NOTES_COALESCE_IDLE_MS * 2 + 1, 's1')).toBe(true);
    expect(c.shouldPush(NOTES_COALESCE_IDLE_MS * 2 + 50, 's1')).toBe(false);
  });

  it('steadily typing for longer than the idle limit stays one step', () => {
    const c = createEditCoalescer();
    let pushes = 0;
    for (let t = 0; t <= 5000; t += 100) if (c.shouldPush(t, 's1')) pushes += 1;
    expect(pushes).toBe(1);
  });

  it('end() (blur, undo, deck swap) closes the step', () => {
    const c = createEditCoalescer();
    c.shouldPush(0, 's1');
    c.end();
    expect(c.shouldPush(10, 's1')).toBe(true);
  });

  it('a different key (another slide) starts a new step even without a gap', () => {
    const c = createEditCoalescer();
    c.shouldPush(0, 's1');
    expect(c.shouldPush(10, 's2')).toBe(true);
    expect(c.shouldPush(20, 's2')).toBe(false);
  });

  it('an IME composition suspends the idle rule and resumes it afterwards', () => {
    const c = createEditCoalescer();
    expect(c.shouldPush(0, 's1')).toBe(true);
    c.hold(true);
    expect(c.shouldPush(5000, 's1')).toBe(false); // slow composition: still the same step
    c.hold(false, 5100);
    expect(c.shouldPush(5200, 's1')).toBe(false); // the committing input right after compositionend joins it
    expect(c.shouldPush(5200 + NOTES_COALESCE_IDLE_MS + 1, 's1')).toBe(true);
  });

  it('end() also releases a composition hold (blur mid-composition)', () => {
    const c = createEditCoalescer();
    c.shouldPush(0, 's1');
    c.hold(true);
    c.end();
    expect(c.shouldPush(10, 's1')).toBe(true);
    expect(c.shouldPush(10 + NOTES_COALESCE_IDLE_MS + 1, 's1')).toBe(true);
  });

  it('honours a custom idle limit', () => {
    const c = createEditCoalescer(100);
    c.shouldPush(0, 'k');
    expect(c.shouldPush(101, 'k')).toBe(true);
  });
});
