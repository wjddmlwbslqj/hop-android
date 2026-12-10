import { describe, expect, it } from 'vitest';
import { mapLimited } from './map-limited';

const tick = () => new Promise((resolve) => setTimeout(resolve, 1));

describe('mapLimited', () => {
  it('keeps input order and never exceeds the limit', async () => {
    let running = 0;
    let peak = 0;
    const out = await mapLimited([5, 1, 4, 2, 3, 0, 6, 7], 3, async (n) => {
      running += 1;
      peak = Math.max(peak, running);
      await new Promise((resolve) => setTimeout(resolve, n));
      running -= 1;
      return n * 10;
    });
    expect(out).toEqual([50, 10, 40, 20, 30, 0, 60, 70]);
    expect(peak).toBe(3);
  });

  it('starts no new task after one fails', async () => {
    let started = 0;
    const run = mapLimited(Array.from({ length: 20 }, (_, i) => i), 6, async (i) => {
      started += 1;
      await tick();
      if (i === 0) throw new Error('boom');
      return i;
    });
    await expect(run).rejects.toThrow('boom');
    await new Promise((resolve) => setTimeout(resolve, 30));
    expect(started).toBeLessThanOrEqual(6);
  });
});
