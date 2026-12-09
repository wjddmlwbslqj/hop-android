import { describe, expect, it } from 'vitest';
import { BackStack } from './back-stack';

function harness() {
  const log: string[] = [];
  let depth = 0;
  const history = {
    pushState: () => { depth += 1; log.push('push'); },
    back: () => { depth -= 1; log.push('back'); },
  };
  const closed: string[] = [];
  const stack = new BackStack(history, (key) => closed.push(key));
  return { stack, closed, log, depth: () => depth };
}

describe('BackStack (mob-13)', () => {
  it('closes the topmost overlay first, then the next one', () => {
    const h = harness();
    h.stack.sync(['side-sheet']);
    h.stack.sync(['side-sheet', 'dialog']);
    expect(h.depth()).toBe(2);
    expect(h.stack.onPopState()).toBe(true);
    expect(h.closed).toEqual(['dialog']);
    h.stack.sync(['side-sheet']);
    expect(h.stack.onPopState()).toBe(true);
    expect(h.closed).toEqual(['dialog', 'side-sheet']);
    expect(h.stack.depth()).toBe(0);
  });

  it('consumes the history entry of an overlay closed by the user and swallows its popstate', () => {
    const h = harness();
    h.stack.sync(['outline', 'focus']);
    h.stack.sync(['outline']);
    expect(h.log).toEqual(['push', 'push', 'back']);
    expect(h.stack.onPopState()).toBe(false);
    expect(h.closed).toEqual([]);
    expect(h.stack.onPopState()).toBe(true);
    expect(h.closed).toEqual(['outline']);
  });

  it('falls through (no close) when nothing is open', () => {
    const h = harness();
    expect(h.stack.onPopState()).toBe(false);
    h.stack.sync([]);
    expect(h.log).toEqual([]);
  });

  it('never traps Back: an overlay that ignores its close action is not re-registered until it goes away', () => {
    const h = harness();
    h.stack.sync(['pane']);
    expect(h.stack.onPopState()).toBe(true);
    h.stack.sync(['pane']);
    expect(h.stack.depth()).toBe(0);
    expect(h.log).toEqual(['push']);
    expect(h.stack.onPopState()).toBe(false);
    h.stack.sync([]);
    h.stack.sync(['pane']);
    expect(h.stack.depth()).toBe(1);
  });

  it('keeps an overlay whose close raised a confirm dialog, with the dialog on top', () => {
    const h = harness();
    h.stack.sync(['canvas']);
    h.stack.onPopState();
    h.stack.sync(['canvas', 'discard-dialog']);
    expect(h.stack.depth()).toBe(2);
    h.stack.onPopState();
    expect(h.closed).toEqual(['canvas', 'discard-dialog']);
    h.stack.sync(['canvas']);
    expect(h.stack.depth()).toBe(1);
  });

  it('swapping one overlay for another (a parked pane) costs no history traffic', () => {
    const h = harness();
    h.stack.sync(['doc-canvas']);
    h.stack.sync(['side-sheet']);
    h.stack.sync(['doc-canvas']);
    expect(h.log).toEqual(['push']);
    expect(h.depth()).toBe(1);
  });
});

/** History whose pops are delivered later, like a browser (back/go are asynchronous). */
function asyncHarness() {
  const entries: string[] = [];
  const pendingPops: number[] = [];
  const log: string[] = [];
  const history = {
    pushState: (data: unknown) => { entries.push(JSON.stringify(data)); log.push('push'); },
    back: () => { pendingPops.push(1); log.push('back'); },
    go: (delta: number) => { pendingPops.push(-delta); log.push(`go(${delta})`); },
  };
  const stack = new BackStack(history, () => {});
  /** delivers the oldest pending pop; false when nothing was pending */
  const deliver = (): boolean => {
    const n = pendingPops.shift();
    if (n === undefined) return false;
    entries.splice(entries.length - n, n);
    stack.onPopState();
    return true;
  };
  return { stack, log, entries, deliver };
}

describe('BackStack with asynchronous history (no drift out of the app)', () => {
  it('never pushes while its own pop is pending, and ends with one entry per open overlay', () => {
    const h = asyncHarness();
    h.stack.sync(['canvas', 'dialog']);
    h.stack.sync(['canvas']);
    h.stack.sync(['canvas', 'find']);
    expect(h.log).toEqual(['push', 'push', 'back']);
    h.deliver();
    expect(h.log).toEqual(['push', 'push', 'back', 'push']);
    expect(h.entries).toHaveLength(2);
  });

  it('drops several entries in one traversal and never below its own entries', () => {
    const h = asyncHarness();
    h.stack.sync(['a', 'b', 'c']);
    h.stack.sync([]);
    expect(h.log).toEqual(['push', 'push', 'push', 'go(-3)']);
    h.deliver();
    expect(h.entries).toHaveLength(0);
    for (let i = 0; i < 20; i += 1) {
      h.stack.sync(i % 2 ? ['x'] : ['x', 'y']);
      while (h.deliver());
    }
    h.stack.sync([]);
    while (h.deliver());
    expect(h.entries).toHaveLength(0);
  });
});

