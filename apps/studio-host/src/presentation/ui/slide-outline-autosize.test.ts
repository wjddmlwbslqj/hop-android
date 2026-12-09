import { describe, expect, it } from 'vitest';
import { autosizeBatch, createLazyAutosizer } from './slide-outline-autosize';

// wire-03: one forced layout per batch. A read of scrollHeight after a style write forces layout; interleaving
// write/read per row forced n layouts of a growing list (O(n^2) to open a large outline).
function fakeInputs(n: number, log: string[]) {
  return Array.from({ length: n }, (_v, i) => {
    const style = { _h: '', set height(v: string) { log.push('w'); this._h = v; }, get height() { return this._h; } };
    return { style, get scrollHeight() { log.push('r'); return 20 + i; } } as unknown as HTMLTextAreaElement;
  });
}

/** number of write -> read transitions = forced synchronous layouts */
const forcedLayouts = (log: string[]) => log.reduce((n, op, i) => (op === 'r' && log[i - 1] === 'w' ? n + 1 : n), 0);

describe('autosizeBatch', () => {
  it('sizes every row to its text', () => {
    const inputs = fakeInputs(3, []);
    autosizeBatch(inputs);
    expect(inputs.map((input) => input.style.height)).toEqual(['20px', '21px', '22px']);
  });

  it('forces a single layout for 3200 rows (400 slides x 8 rows)', () => {
    const log: string[] = [];
    autosizeBatch(fakeInputs(3200, log));
    expect(forcedLayouts(log)).toBe(1);
  });

  it('does nothing for an empty batch', () => {
    expect(() => autosizeBatch([])).not.toThrow();
  });
});

describe('createLazyAutosizer without IntersectionObserver (node, old WebViews)', () => {
  it('sizes at once in one batch', () => {
    const log: string[] = [];
    const inputs = fakeInputs(5, log);
    createLazyAutosizer().request(inputs);
    expect(forcedLayouts(log)).toBe(1);
    expect(inputs[4].style.height).toBe('24px');
  });
});
