import { describe, expect, it } from 'vitest';
import { bodyBox, chartEl, para, shapeEl, tableEl, textBox, titleBox } from '../test-support/deck-fixtures';
import { createBlankDeck, createSlideFromLayout, createTextElement, type Slide, type SlideElement } from './slide-model';
import {
  contentArea,
  estimateTextExtentHeight,
  occupiedRects,
  overlapArea,
  pickFreeBox,
  rotatedBounds,
  titleBottom,
  type Rect,
} from './slide-placement';
import { chartElementFromSpec, chartBox, tableForSlide } from './slide-sheet-link';
import { getSlideTheme } from './themes';

const SIZE = { slideWidthPt: 960, slideHeightPt: 540 };
const THEME = getSlideTheme('clean');
const WANT = { w: 700, h: 372 };

const slideOf = (elements: SlideElement[]): Slide => ({
  id: 's1', title: 'T', layout: 'blank', transition: 'none', transitionMs: 0, notes: '', elements,
});
const layoutSlide = (layout: Parameters<typeof createSlideFromLayout>[0]): Slide => createSlideFromLayout(layout, THEME, 'en', 960, 540);
const free = (slide: Pick<Slide, 'elements'>, wish: { w: number; h: number; preferred?: Rect } = WANT) => pickFreeBox(slide, SIZE, wish);
const covers = (box: Rect, slide: Pick<Slide, 'elements'>): number => occupiedRects(slide).reduce((sum, r) => sum + overlapArea(box, r), 0);

describe('occupiedRects', () => {
  it('uses the whole box of tables, charts and boxes with a visible fill, the text extent of plain text', () => {
    const body = bodyBox('b', ['one', 'two', 'three']);
    const table = tableEl('t', [['a', 'b'], ['c', 'd']]);
    const rects = occupiedRects(slideOf([body, table]));
    expect(rects).toHaveLength(2);
    expect(rects[0].h).toBeLessThan(body.h);
    expect(rects[0].h).toBeGreaterThan(60);
    expect(rects[1]).toMatchObject({ x: table.x, y: table.y, w: table.w, h: table.h });
    const filled = createTextElement({ id: 'f', x: 10, y: 10, w: 300, h: 200, fill: '#FFF2CC', paragraphs: [para('x')] });
    expect(occupiedRects(slideOf([filled]))[0]).toMatchObject({ w: 300, h: 200 });
  });

  it('ignores empty unstyled text boxes and thin decoration bars', () => {
    const empty = createTextElement({ id: 'e', x: 0, y: 0, w: 400, h: 100, paragraphs: [para('   ')] });
    expect(occupiedRects(slideOf([empty]))).toHaveLength(0);
    expect(occupiedRects(layoutSlide('title-content')).every((r) => r.h > 14)).toBe(true);
    expect(occupiedRects(layoutSlide('title'))).toHaveLength(2); // title + subtitle, not the 12 pt top bar
  });

  it('honours vertical alignment of the text extent and rotation of boxes', () => {
    const mid = createTextElement({ id: 'm', x: 0, y: 0, w: 400, h: 300, verticalAlign: 'middle', paragraphs: [para('one line')] });
    const [r] = occupiedRects(slideOf([mid]));
    expect(r.y).toBeGreaterThan(80);
    expect(r.y + r.h).toBeLessThan(220);
    const bounds = rotatedBounds({ x: 100, y: 100, w: 200, h: 100, rotation: 90 });
    expect(bounds.w).toBeCloseTo(100);
    expect(bounds.h).toBeCloseTo(200);
    expect(bounds.x).toBeCloseTo(150);
  });

  it('survives NaN geometry and caps very large slides', () => {
    const bad = { ...(shapeEl('x', 'a') as object), x: Number.NaN, w: Number.POSITIVE_INFINITY } as SlideElement;
    expect(occupiedRects(slideOf([bad]))).toEqual([]);
    const many = Array.from({ length: 500 }, (_v, i) => chartEl(`c${i}`));
    expect(occupiedRects(slideOf(many)).length).toBeLessThanOrEqual(80);
  });

  it('estimates taller extents for more text and narrower boxes', () => {
    const few = bodyBox('a', ['one']) as ReturnType<typeof createTextElement>;
    const many = bodyBox('b', ['one', 'two', 'three', 'four', 'five']) as ReturnType<typeof createTextElement>;
    expect(estimateTextExtentHeight(many)).toBeGreaterThan(estimateTextExtentHeight(few));
    const narrow = { ...few, w: 120, paragraphs: [para('가나다라마바사아자차카타파하 '.repeat(4))] };
    expect(estimateTextExtentHeight(narrow)).toBeGreaterThan(estimateTextExtentHeight(few));
  });
});

describe('contentArea / titleBottom', () => {
  it('starts below the title text and stays inside the margins', () => {
    const slide = layoutSlide('title-content');
    const bottom = titleBottom(slide, SIZE) as number;
    expect(bottom).toBeGreaterThan(60);
    expect(bottom).toBeLessThan(110);
    const area = contentArea(slide, SIZE);
    expect(area.y).toBeGreaterThanOrEqual(bottom);
    expect(area.x).toBe(48);
    expect(area.x + area.w).toBe(960 - 48);
    expect(area.y + area.h).toBe(540 - 48);
  });

  it('no title in the upper part: the area starts at the margin', () => {
    expect(titleBottom(slideOf([textBox('a', ['body text only'], { x: 60, y: 400, w: 300, h: 60 })]), SIZE)).toBeNull();
    expect(contentArea(slideOf([]), SIZE).y).toBe(48);
    // a heading far down the slide is not a title band
    const low = createTextElement({ id: 'l', x: 60, y: 420, w: 600, h: 60, paragraphs: [para([{ text: 'Big', fontSize: 40, bold: true }])] });
    expect(titleBottom(slideOf([low]), SIZE)).toBeNull();
  });
});

describe('pickFreeBox', () => {
  it('keeps the preferred box on an empty slide and a blank layout', () => {
    const preferred = chartBox({ widthPt: 960, heightPt: 540 });
    const got = free(slideOf([]), { ...WANT, preferred });
    expect(got).toMatchObject({ x: preferred.x, y: preferred.y, w: preferred.w, h: preferred.h, strategy: 'free', overlap: 0 });
    expect(free(layoutSlide('blank'), { ...WANT, preferred }).strategy).toBe('free');
  });

  it('title + body slide: the new box avoids the bullet text (shrunk below it) and stays below the title', () => {
    const slide = layoutSlide('title-content');
    const preferred = chartBox({ widthPt: 960, heightPt: 540 });
    const got = free(slide, { ...WANT, preferred });
    expect(got.strategy).toBe('shrunk');
    expect(got.overlap).toBe(0);
    expect(covers(got, slide)).toBeLessThan(12);
    expect(got.y).toBeGreaterThan(titleBottom(slide, SIZE) as number);
    expect(got.x).toBeGreaterThanOrEqual(48);
    expect(got.x + got.w).toBeLessThanOrEqual(960 - 48);
    expect(got.y + got.h).toBeLessThanOrEqual(540 - 48 + 1);
    expect(got.w).toBeGreaterThanOrEqual(WANT.w * 0.6 - 1);
    expect(got.h).toBeGreaterThanOrEqual(WANT.h * 0.6 - 1);
  });

  it('two-column layout: both columns are filled boxes, so there is no free place and it falls back to centred', () => {
    const slide = layoutSlide('two-column');
    const got = free(slide);
    expect(got.strategy).toBe('centered');
    expect(got.overlap).toBeGreaterThan(0);
  });

  it('a picture on the left half sends the new box to the right half', () => {
    const picture: SlideElement = { ...(chartEl('p') as object), id: 'p', kind: 'chart', x: 48, y: 60, w: 420, h: 420 } as SlideElement;
    const got = free(slideOf([picture]), { w: 380, h: 300 });
    expect(got.strategy).toBe('free');
    expect(got.x).toBeGreaterThanOrEqual(48 + 420);
    expect(covers(got, slideOf([picture]))).toBe(0);
  });

  it('a full slide (every region covered) falls back to the preferred / centred box instead of failing', () => {
    const wall = Array.from({ length: 12 }, (_v, i) => chartEl(`w${i}`));
    const full = wall.map((c, i) => ({ ...c, x: (i % 4) * 240, y: Math.floor(i / 4) * 180, w: 240, h: 180 }));
    const got = free(slideOf(full));
    expect(got.strategy).toBe('centered');
    expect(got.x).toBeGreaterThanOrEqual(0);
    expect(got.x + got.w).toBeLessThanOrEqual(960);
    const wished = free(slideOf(full), { ...WANT, preferred: { x: 100, y: 120, w: 700, h: 372 } });
    expect(wished).toMatchObject({ x: 100, y: 120, strategy: 'centered' });
  });

  it('no free rectangle but a clearly better place than the default: the least-covering box, inside the slide', () => {
    // a big chart on the left, only a 200 pt sliver on the right: the table (449 x 148, min 270 x 89 shrunk) cannot fit
    const left: SlideElement = { ...(chartEl('left') as object), id: 'left', kind: 'chart', x: 48, y: 120, w: 652, h: 372 } as SlideElement;
    const slide = slideOf([left]);
    const preferred = { x: 256, y: 160, w: 449, h: 148 };
    const got = free(slide, { w: 449, h: 148, preferred });
    expect(got.strategy).toBe('overlap');
    expect(got.overlap).toBeLessThan(0.4 * got.w * got.h);
    expect(covers(got, slide)).toBeLessThan(covers(preferred, slide));
    expect(got.x).toBeGreaterThanOrEqual(0);
    expect(got.x + got.w).toBeLessThanOrEqual(960);
    expect(got.y).toBeGreaterThanOrEqual(0);
    expect(got.y + got.h).toBeLessThanOrEqual(540);
    expect(got.w).toBeGreaterThanOrEqual(449 * 0.6 - 1);
  });

  it('the least-covering fallback does not shrink more than it gains (a wall of boxes keeps the default)', () => {
    const wall = Array.from({ length: 12 }, (_v, i) => ({ ...(chartEl(`w${i}`) as object), id: `w${i}`, kind: 'chart', x: (i % 4) * 240, y: Math.floor(i / 4) * 180, w: 240, h: 180 } as SlideElement));
    const preferred = { x: 100, y: 120, w: 449, h: 148 };
    expect(free(slideOf(wall), { w: 449, h: 148, preferred })).toMatchObject({ ...preferred, strategy: 'centered' });
  });

  it('never shrinks below the minimum and respects minScale', () => {
    const strip = createTextElement({ id: 'strip', x: 0, y: 0, w: 960, h: 470, fill: '#EEEEEE', paragraphs: [para('x')] });
    const got = free(slideOf([strip]), { w: 700, h: 400 });
    expect(got.strategy).toBe('centered');
    const small = free(slideOf([strip]), { w: 120, h: 60 });
    expect(small.w).toBeLessThanOrEqual(120);
  });

  it('is deterministic and does not mutate the slide', () => {
    const slide = layoutSlide('title-content');
    const before = JSON.stringify(slide);
    const a = free(slide);
    const b = free(slide);
    expect(a).toEqual(b);
    expect(JSON.stringify(slide)).toBe(before);
  });

  it('hostile inputs: NaN / negative / absurd sizes and slides with many elements never throw and stay finite', () => {
    const slide = slideOf(Array.from({ length: 200 }, (_v, i) => chartEl(`c${i}`)).map((c, i) => ({ ...c, x: (i * 37) % 900, y: (i * 53) % 480, w: 60, h: 40 })));
    for (const wish of [{ w: Number.NaN, h: 100 }, { w: -5, h: -5 }, { w: 1e9, h: 1e9 }, { w: 0, h: 0 }, { w: 700, h: 372 }]) {
      const started = Date.now();
      const got = pickFreeBox(slide, SIZE, wish);
      expect(Date.now() - started).toBeLessThan(1500);
      for (const v of [got.x, got.y, got.w, got.h]) expect(Number.isFinite(v)).toBe(true);
      expect(got.w).toBeGreaterThan(0);
      expect(got.h).toBeGreaterThan(0);
    }
    expect(Number.isFinite(pickFreeBox(slideOf([]), { slideWidthPt: Number.NaN, slideHeightPt: 540 }, WANT).x)).toBe(true);
  });

  it('4:3 slides use the narrower area', () => {
    const size = { slideWidthPt: 720, slideHeightPt: 540 };
    const got = pickFreeBox(slideOf([]), size, { w: 900, h: 300 });
    expect(got.w).toBeLessThanOrEqual(720);
    expect(got.x).toBeGreaterThanOrEqual(0);
  });
});

describe('slide-sheet-link uses the placement', () => {
  const deck = { ...createBlankDeck('en'), themeId: 'clean' as const };
  const snapshot = {
    rows: 3, cols: 3,
    cells: [['A', 'B', 'C'], ['1', '2', '3'], ['4', '5', '6']].map((r) => r.map((text) => ({ text }))),
  };

  it('new charts land below the body text of a title + content slide, and on the default box without a slide', () => {
    const slide = layoutSlide('title-content');
    const spec = { kind: 'column', title: 'T', categories: ['a', 'b'], series: [{ name: 's', values: [1, 2] }] } as never;
    const plain = chartElementFromSpec(spec, deck, { lang: 'en' });
    const placed = chartElementFromSpec(spec, deck, { lang: 'en', slide });
    expect(plain.y).toBe(chartBox({ widthPt: 960, heightPt: 540 }).y);
    expect(placed.y).toBeGreaterThan(plain.y);
    expect(covers(placed, slide)).toBeLessThan(12);
    expect(chartElementFromSpec(spec, deck, { lang: 'en', slide, box: { y: 10 } }).y).toBe(10);
  });

  it('new tables avoid existing content too, and keep their size when there is room', () => {
    const slide = layoutSlide('title-content');
    const plain = tableForSlide(snapshot as never, deck, {});
    const placed = tableForSlide(snapshot as never, deck, { slide });
    expect(covers(placed.element, slide)).toBeLessThan(12);
    expect(placed.element.y).toBeGreaterThan(plain.element.y - 1);
    const onBlank = tableForSlide(snapshot as never, deck, { slide: layoutSlide('blank') });
    expect(onBlank.element.x).toBe(plain.element.x);
    expect(onBlank.element.y).toBe(plain.element.y);
  });

  it('a slide with no free place keeps the default table box (centred fallback)', () => {
    const wall = Array.from({ length: 12 }, (_v, i) => ({ ...chartEl(`w${i}`), x: (i % 4) * 240, y: Math.floor(i / 4) * 180, w: 240, h: 180 }));
    const plain = tableForSlide(snapshot as never, deck, {});
    const placed = tableForSlide(snapshot as never, deck, { slide: slideOf(wall) });
    expect(placed.element.x).toBe(plain.element.x);
    expect(placed.element.y).toBe(plain.element.y);
  });
});

describe('titles as placement anchors', () => {
  it('uses the title text, not the whole title box, so a tall empty title box does not waste the slide', () => {
    const tall = titleBox('t', 'Title');
    const slide = slideOf([{ ...tall, h: 300 }]);
    expect(titleBottom(slide, SIZE) as number).toBeLessThan(120);
  });
});
