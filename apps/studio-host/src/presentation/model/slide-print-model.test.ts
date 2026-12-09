import { describe, expect, it } from 'vitest';
import {
  DEFAULT_PRINT_CHOICE,
  fitNotesFont,
  formatSlideRangeText,
  gridFor,
  normalizeSlidesPerPage,
  parseSlideRangeText,
  planSlidePrint,
  resolvePrintChoice,
  resolvePrintRange,
  type PlanInput,
  type SlidePrintChoice,
  type SlidePrintPlan,
} from './slide-print-model';

const slides = (n: number, notes: (i: number) => string = () => '') => Array.from({ length: n }, (_, i) => ({ index: i, notes: notes(i) }));
const plan = (over: Partial<PlanInput> = {}): SlidePrintPlan =>
  planSlidePrint({ slideWidth: 960, slideHeight: 540, slides: slides(7), perPage: 1, includeNotes: false, ...over });

describe('normalizeSlidesPerPage', () => {
  it('keeps the four layouts and falls back to 1', () => {
    expect([1, 2, 4, 6].map(normalizeSlidesPerPage)).toEqual([1, 2, 4, 6]);
    expect([0, 3, 5, 9, NaN, '4', undefined].map(normalizeSlidesPerPage)).toEqual([1, 1, 1, 1, 1, 4, 1]);
  });
});

describe('resolvePrintRange', () => {
  it('all / current', () => {
    expect(resolvePrintRange(4, 2, { kind: 'all' })).toEqual([0, 1, 2, 3]);
    expect(resolvePrintRange(4, 2, { kind: 'current' })).toEqual([2]);
    expect(resolvePrintRange(4, 99, { kind: 'current' })).toEqual([3]);
    expect(resolvePrintRange(4, -3, { kind: 'current' })).toEqual([0]);
    expect(resolvePrintRange(4, Number.NaN, { kind: 'current' })).toEqual([0]);
  });
  it('indices are sorted, unique and bounded', () => {
    expect(resolvePrintRange(5, 0, { kind: 'indices', indices: [4, 1, 1, 9, -1, 2.7] })).toEqual([1, 2, 4]);
    expect(resolvePrintRange(5, 0, { kind: 'indices', indices: [] })).toEqual([]);
  });
  it('an empty deck prints nothing', () => {
    expect(resolvePrintRange(0, 0, { kind: 'all' })).toEqual([]);
    expect(resolvePrintRange(0, 0, { kind: 'current' })).toEqual([]);
  });
});

describe('parseSlideRangeText', () => {
  const ok = (text: string, count = 10) => {
    const r = parseSlideRangeText(text, count);
    return r.ok ? r.indices : r.reason;
  };
  it('numbers, spans and mixes', () => {
    expect(ok('3')).toEqual([2]);
    expect(ok('1-3, 5')).toEqual([0, 1, 2, 4]);
    expect(ok('1-3;5 7')).toEqual([0, 1, 2, 4, 6]);
    expect(ok('8-')).toEqual([7, 8, 9]);
    expect(ok('-3')).toEqual([0, 1, 2]);
    expect(ok('2, 2, 1-2')).toEqual([0, 1]);
  });
  it('a reversed span is read the other way round', () => {
    expect(ok('5-3')).toEqual([2, 3, 4]);
  });
  it('full-width characters from a Korean IME', () => {
    expect(ok('１－３，５')).toEqual([0, 1, 2, 4]);
    expect(ok('２～４')).toEqual([1, 2, 3]);
  });
  it('reports why it failed', () => {
    expect(ok('')).toBe('empty');
    expect(ok('  ,  ')).toBe('empty');
    expect(ok('abc')).toBe('invalid');
    expect(ok('1-3-5')).toBe('invalid');
    expect(ok('-')).toBe('invalid');
    expect(ok('0')).toBe('outOfRange');
    expect(ok('11')).toBe('outOfRange');
    expect(ok('9-12')).toBe('outOfRange');
    expect(ok('1', 0)).toBe('outOfRange');
  });
  it('formatSlideRangeText round-trips', () => {
    expect(formatSlideRangeText([0, 1, 2, 4, 6, 7])).toBe('1-3, 5, 7-8');
    expect(formatSlideRangeText([])).toBe('');
    const r = parseSlideRangeText(formatSlideRangeText([0, 1, 2, 4, 6, 7]), 10);
    expect(r).toEqual({ ok: true, indices: [0, 1, 2, 4, 6, 7] });
  });
});

describe('resolvePrintChoice', () => {
  const choice = (over: Partial<SlidePrintChoice>): SlidePrintChoice => ({ ...DEFAULT_PRINT_CHOICE, ...over });
  it('all and current ignore the custom text', () => {
    expect(resolvePrintChoice(choice({ range: 'all', customText: 'garbage' }), 3, 1)).toEqual({ ok: true, indices: [0, 1, 2] });
    expect(resolvePrintChoice(choice({ range: 'current' }), 3, 1)).toEqual({ ok: true, indices: [1] });
  });
  it('custom parses the text', () => {
    expect(resolvePrintChoice(choice({ range: 'custom', customText: '1, 3' }), 3, 0)).toEqual({ ok: true, indices: [0, 2] });
    expect(resolvePrintChoice(choice({ range: 'custom', customText: '' }), 3, 0)).toEqual({ ok: false, reason: 'empty' });
    expect(resolvePrintChoice(choice({ range: 'custom', customText: '9' }), 3, 0)).toEqual({ ok: false, reason: 'outOfRange' });
    expect(resolvePrintChoice(choice({ range: 'custom', customText: 'x' }), 3, 0)).toEqual({ ok: false, reason: 'invalid' });
  });
  it('an empty deck never prints', () => {
    expect(resolvePrintChoice(choice({ range: 'all' }), 0, 0)).toEqual({ ok: false, reason: 'noSlides' });
  });
});

describe('gridFor', () => {
  it('portrait / landscape grids', () => {
    expect([1, 2, 4, 6].map((n) => gridFor(n as 1 | 2 | 4 | 6, 'portrait'))).toEqual([{ cols: 1, rows: 1 }, { cols: 1, rows: 2 }, { cols: 2, rows: 2 }, { cols: 2, rows: 3 }]);
    expect([1, 2, 4, 6].map((n) => gridFor(n as 1 | 2 | 4 | 6, 'landscape'))).toEqual([{ cols: 1, rows: 1 }, { cols: 2, rows: 1 }, { cols: 2, rows: 2 }, { cols: 3, rows: 2 }]);
  });
});

describe('planSlidePrint page counts', () => {
  it.each([
    [1, 7, 7],
    [2, 7, 4],
    [4, 7, 2],
    [6, 7, 2],
    [6, 6, 1],
    [6, 12, 2],
    [4, 1, 1],
  ])('%i per page, %i slides -> %i pages', (perPage, count, pages) => {
    const p = plan({ perPage: perPage as 1 | 2 | 4 | 6, slides: slides(count) });
    expect(p.pageCount).toBe(pages);
    expect(p.pages).toHaveLength(pages);
    expect(p.slideCount).toBe(count);
    expect(p.pages.reduce((n, pg) => n + pg.slots.length, 0)).toBe(count);
    for (const pg of p.pages.slice(0, -1)) expect(pg.slots).toHaveLength(perPage);
  });

  it('nothing to print is zero pages', () => {
    const p = plan({ slides: [] });
    expect(p.pageCount).toBe(0);
    expect(p.pages).toEqual([]);
  });

  it('keeps the slide order and the original slide indices', () => {
    const p = plan({ perPage: 2, slides: [{ index: 3, notes: '' }, { index: 5, notes: '' }, { index: 8, notes: '' }] });
    expect(p.pages.map((pg) => pg.slots.map((s) => s.slideIndex))).toEqual([[3, 5], [8]]);
  });
});

describe('planSlidePrint orientation (auto)', () => {
  it('a wide slide alone on a page is landscape and fills the printable width', () => {
    const p = plan();
    expect(p.orientation).toBe('landscape');
    expect([p.pageWidthMm, p.pageHeightMm]).toEqual([297, 210]);
    const box = p.pages[0].slots[0].box;
    expect(box.w).toBeCloseTo(277, 1);
    expect(box.h).toBeCloseTo(155.81, 1);
    expect(box.x).toBeCloseTo(10, 1);
    expect(box.y + box.h / 2).toBeCloseTo(105, 1);
  });
  it('a 4:3 slide alone is landscape as well (taller than wide never happens for slides)', () => {
    expect(plan({ slideWidth: 720, slideHeight: 540 }).orientation).toBe('landscape');
  });
  it('a portrait-shaped slide is portrait', () => {
    expect(plan({ slideWidth: 540, slideHeight: 960 }).orientation).toBe('portrait');
  });
  it('two stacked 16:9 slides use a portrait page', () => {
    const p = plan({ perPage: 2 });
    expect(p.orientation).toBe('portrait');
    const [a, b] = p.pages[0].slots;
    expect(a.box.w).toBeCloseTo(190, 1);
    expect(b.box.y).toBeGreaterThan(a.box.y + a.box.h);
  });
  it('four 16:9 slides use a landscape page (2 x 2)', () => {
    const p = plan({ perPage: 4 });
    expect(p.orientation).toBe('landscape');
    const [a, b, c, d] = p.pages[0].slots.map((s) => s.box);
    expect(b.x).toBeGreaterThan(a.x + a.w);
    expect(c.y).toBeGreaterThan(a.y + a.h);
    expect(d.x).toBeCloseTo(b.x, 1);
    expect(d.y).toBeCloseTo(c.y, 1);
  });
  it('six slides: portrait on a tie', () => {
    expect(plan({ perPage: 6 }).orientation).toBe('portrait');
  });
  it('an explicit orientation wins', () => {
    expect(plan({ orientation: 'portrait' }).orientation).toBe('portrait');
    expect(plan({ perPage: 4, orientation: 'portrait' }).orientation).toBe('portrait');
  });
  it('@page is sized to the page with no margin (the margin is inside the page box)', () => {
    expect(plan().pageCss).toBe('@page { size: 297mm 210mm; margin: 0mm; }');
    expect(plan({ perPage: 2 }).pageCss).toBe('@page { size: 210mm 297mm; margin: 0mm; }');
  });
});

describe('planSlidePrint geometry', () => {
  const inside = (b: { x: number; y: number; w: number; h: number }, p: SlidePrintPlan) => {
    expect(b.x).toBeGreaterThanOrEqual(p.marginMm - 0.01);
    expect(b.y).toBeGreaterThanOrEqual(p.marginMm - 0.01);
    expect(b.x + b.w).toBeLessThanOrEqual(p.pageWidthMm - p.marginMm + 0.01);
    expect(b.y + b.h).toBeLessThanOrEqual(p.pageHeightMm - p.marginMm + 0.01);
  };
  const overlaps = (a: { x: number; y: number; w: number; h: number }, b: { x: number; y: number; w: number; h: number }) =>
    a.x < b.x + b.w - 0.01 && b.x < a.x + a.w - 0.01 && a.y < b.y + b.h - 0.01 && b.y < a.y + a.h - 0.01;

  it.each([1, 2, 4, 6] as const)('%i per page: every box is inside the printable area and none overlap (with and without notes)', (perPage) => {
    for (const includeNotes of [false, true]) {
      for (const [w, h] of [[960, 540], [720, 540]]) {
        const p = plan({ perPage, includeNotes, slideWidth: w, slideHeight: h, slides: slides(perPage, (i) => `Speaker note ${i} 발표자 노트`) });
        for (const pg of p.pages) {
          const boxes = pg.slots.flatMap((s) => (s.notes ? [s.box, s.notes] : [s.box]));
          boxes.forEach((b) => inside(b, p));
          for (let i = 0; i < boxes.length; i += 1) for (let j = i + 1; j < boxes.length; j += 1) expect(overlaps(boxes[i], boxes[j])).toBe(false);
        }
      }
    }
  });

  it('keeps the slide aspect ratio and a css scale that matches the box', () => {
    const p = plan({ perPage: 4, slideWidth: 720, slideHeight: 540 });
    for (const slot of p.pages[0].slots) {
      expect(slot.box.w / slot.box.h).toBeCloseTo(720 / 540, 2);
      // 1 css px = 0.2646 mm
      expect(720 * slot.cssScale * (25.4 / 96)).toBeCloseTo(slot.box.w, 1);
    }
  });

  it('all slots of a job have the same size (a short last page does not stretch)', () => {
    const p = plan({ perPage: 6, slides: slides(8) });
    const sizes = new Set(p.pages.flatMap((pg) => pg.slots.map((s) => `${s.box.w}x${s.box.h}`)));
    expect(sizes.size).toBe(1);
    expect(p.pages[1].slots).toHaveLength(2);
  });

  it('the first slot of the last page sits where the first slot of the first page does', () => {
    const p = plan({ perPage: 4, slides: slides(5) });
    expect(p.pages[1].slots[0].box).toEqual(p.pages[0].slots[0].box);
  });

  it('tolerates a degenerate slide size', () => {
    const p = plan({ slideWidth: 0, slideHeight: 0 });
    expect(p.pageCount).toBe(7);
    expect(Number.isFinite(p.pages[0].slots[0].cssScale)).toBe(true);
  });
});

describe('planSlidePrint notes', () => {
  it('notes off: no notes boxes', () => {
    const p = plan({ slides: slides(2, () => 'hello'), includeNotes: false });
    expect(p.notesIncluded).toBe(false);
    expect(p.pages[0].slots.every((s) => s.notes === null)).toBe(true);
  });

  it('notes on but no slide has notes: nothing is reserved', () => {
    const p = plan({ slides: slides(2, () => '   '), includeNotes: true });
    expect(p.notesIncluded).toBe(false);
    const off = plan({ slides: slides(2, () => '   '), includeNotes: false });
    expect(p.pages[0].slots[0].box).toEqual(off.pages[0].slots[0].box);
  });

  it('one slide per page with notes is a portrait notes page: slide on top, notes underneath', () => {
    const p = plan({ slides: slides(2, (i) => (i === 0 ? '첫 번째 노트\nsecond line' : '')), includeNotes: true });
    expect(p.notesIncluded).toBe(true);
    expect(p.orientation).toBe('portrait');
    const [first] = p.pages[0].slots;
    expect(first.notes).not.toBeNull();
    expect(first.notes!.y).toBeGreaterThan(first.box.y + first.box.h);
    expect(first.notes!.text).toBe('첫 번째 노트\nsecond line');
    expect(first.notes!.fontPt).toBe(12);
    expect(first.notes!.truncated).toBe(false);
    // slides without notes still leave the same room (every page looks alike)
    expect(p.pages[1].slots[0].notes).toBeNull();
    expect(p.pages[1].slots[0].box).toEqual(first.box);
  });

  it('notes sit under their own slide in a grid', () => {
    const p = plan({ perPage: 2, slides: slides(2, (i) => `note ${i}`), includeNotes: true });
    const [a, b] = p.pages[0].slots;
    expect(a.notes!.y).toBeGreaterThanOrEqual(a.box.y + a.box.h);
    expect(a.notes!.y + a.notes!.h).toBeLessThanOrEqual(b.box.y + 0.01);
  });

  it('a long note shrinks, then reports truncation', () => {
    const long = '긴 발표자 노트입니다. '.repeat(120);
    const p = plan({ perPage: 4, slides: slides(1, () => long), includeNotes: true });
    const n = p.pages[0].slots[0].notes!;
    expect(n.truncated).toBe(true);
    expect(n.fontPt).toBe(6);
    expect(p.notesTruncated).toBe(1);
    const small = fitNotesFont('short', 100, 40, 12, 7);
    expect(small).toEqual({ fontPt: 12, truncated: false });
  });

  it('fitNotesFont picks the largest size that fits', () => {
    const text = 'x '.repeat(120);
    const big = fitNotesFont(text, 90, 20, 12, 6);
    expect(big.fontPt).toBeLessThan(12);
    expect(big.fontPt).toBeGreaterThanOrEqual(6);
    const roomy = fitNotesFont(text, 90, 200, 12, 6);
    expect(roomy.fontPt).toBe(12);
  });
});
