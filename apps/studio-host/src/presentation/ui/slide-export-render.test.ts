import { describe, expect, it, vi } from 'vitest';
import { createSampleDeck } from '../model/sample-decks';
import { renderSlideImages, type RenderSlidesOptions } from './slide-export-render';

const png = (n: number) => ({ bytes: new Uint8Array(n).fill(7), pixelWidth: 640, pixelHeight: 360 });
const noYield = () => Promise.resolve();

function options(patch: Partial<RenderSlidesOptions> = {}): RenderSlidesOptions {
  return {
    deck: createSampleDeck('pitch', 'en'),
    scale: 1,
    maxBytes: 1_000_000,
    isCancelled: () => false,
    onProgress: () => undefined,
    render: async () => png(10),
    yieldToUi: noYield,
    ...patch,
  };
}

describe('renderSlideImages', () => {
  it('renders every slide in order and reports progress from 0 to total', async () => {
    const progress: Array<[number, number]> = [];
    const result = await renderSlideImages(options({ onProgress: (done, total) => progress.push([done, total]) }));
    const total = createSampleDeck('pitch', 'en').slides.length;
    expect(result.images.map((i) => i.index1)).toEqual(Array.from({ length: total }, (_, i) => i + 1));
    expect(result.failed).toEqual([]);
    expect(result.cancelled).toBe(false);
    expect(progress[0]).toEqual([0, total]);
    expect(progress[progress.length - 1]).toEqual([total, total]);
    expect(result.images[0]).toMatchObject({ widthPx: 640, heightPx: 360 });
  });

  it('skips a slide that fails to render and keeps going', async () => {
    let call = 0;
    const result = await renderSlideImages(options({
      render: async () => {
        call += 1;
        if (call === 2) throw new Error('canvas lost');
        return png(5);
      },
    }));
    expect(result.failed).toEqual([2]);
    expect(result.images.map((i) => i.index1)).not.toContain(2);
    expect(result.images.length).toBe(createSampleDeck('pitch', 'en').slides.length - 1);
  });

  it('stops between slides when cancelled', async () => {
    let calls = 0;
    const result = await renderSlideImages(options({
      isCancelled: () => calls >= 2,
      render: async () => {
        calls += 1;
        return png(3);
      },
    }));
    expect(result.cancelled).toBe(true);
    expect(result.images).toHaveLength(2);
  });

  it('stops with overBudget before the byte budget is exceeded', async () => {
    const render = vi.fn(async () => png(400));
    const result = await renderSlideImages(options({ maxBytes: 1000, render }));
    expect(result.overBudget).toBe(true);
    expect(result.totalBytes).toBeLessThanOrEqual(1000);
    expect(result.images).toHaveLength(2);
    expect(render).toHaveBeenCalledTimes(3);
  });

  it('hands the renderer the snapshot deck, slide and scale', async () => {
    const deck = createSampleDeck('report', 'ko');
    const seen: Array<[unknown, string, number]> = [];
    await renderSlideImages(options({
      deck,
      scale: 1.5,
      render: async (d, slide, scale) => {
        seen.push([d, slide.id, scale]);
        return png(1);
      },
    }));
    expect(seen).toHaveLength(deck.slides.length);
    expect(seen.every(([d, , s]) => d === deck && s === 1.5)).toBe(true);
    expect(seen.map(([, id]) => id)).toEqual(deck.slides.map((s) => s.id));
  });
});
