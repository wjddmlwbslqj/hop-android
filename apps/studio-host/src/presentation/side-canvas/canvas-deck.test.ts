import { describe, expect, it } from 'vitest';
import { cloneDeck } from '../model/slide-model';
import {
  canAddElement,
  canvasBackgroundOf,
  canvasSizeOf,
  canvasSlide,
  CANVAS_TRANSPARENT,
  CANVAS_WHITE,
  clampDeckElements,
  createScratchDeck,
  elementCount,
  isCanvasEmpty,
  MAX_CANVAS_ELEMENTS,
  resizeScratchDeck,
  setCanvasBackground,
} from './canvas-deck';
import { newShape, newTextBox, placeOnCanvas, removeElement, findElement, nudgeElement, cascadePosition, defaultShapeBox, isLinePreset, newPicture, newChart, applyChartSpec, defaultChartBox } from './canvas-elements';
import { elementBounds, isInside } from './canvas-geometry';

describe('scratch deck factory', () => {
  it('builds ONE blank slide of the preset size on a white background', () => {
    const deck = createScratchDeck('banner');
    expect(deck.slides).toHaveLength(1);
    expect(canvasSizeOf(deck)).toEqual({ w: 660, h: 220 });
    expect(canvasSlide(deck).layout).toBe('blank');
    expect(canvasSlide(deck).bg).toBe(CANVAS_WHITE);
    expect(canvasBackgroundOf(deck)).toBe('white');
    expect(isCanvasEmpty(deck)).toBe(true);
  });

  it('accepts a custom size (clamped) and transparent background', () => {
    const deck = createScratchDeck({ w: 99999, h: 3 }, { background: 'transparent' });
    expect(canvasSizeOf(deck)).toEqual({ w: 1600, h: 120 });
    expect(canvasSlide(deck).bg).toBe(CANVAS_TRANSPARENT);
    expect(canvasBackgroundOf(deck)).toBe('transparent');
  });

  it('switches the background without leaving a gradient behind', () => {
    const deck = createScratchDeck('wide');
    canvasSlide(deck).bgGradient = { from: '#000000', to: '#ffffff', angleDeg: 90 };
    setCanvasBackground(deck, 'transparent');
    expect(canvasSlide(deck).bgGradient).toBeUndefined();
    setCanvasBackground(deck, 'white');
    expect(canvasBackgroundOf(deck)).toBe('white');
  });

  it('heals a deck without a slide', () => {
    const deck = createScratchDeck('wide');
    deck.slides = [];
    expect(canvasSlide(deck).elements).toEqual([]);
    expect(deck.slides).toHaveLength(1);
  });

  it('caps the element count', () => {
    const deck = createScratchDeck('wide');
    for (let i = 0; i < MAX_CANVAS_ELEMENTS; i += 1) placeOnCanvas(deck, newShape('rect', canvasSizeOf(deck)));
    expect(elementCount(deck)).toBe(MAX_CANVAS_ELEMENTS);
    expect(canAddElement(deck)).toBe(false);
  });

  it('resizing to another ratio keeps every element reachable and is stable', () => {
    const deck = createScratchDeck('wide');
    const wide = canvasSizeOf(deck);
    for (let i = 0; i < 6; i += 1) placeOnCanvas(deck, newShape('roundRect', wide));
    const last = canvasSlide(deck).elements[5];
    last.x = 520;
    last.y = 280;
    resizeScratchDeck(deck, { w: 660, h: 220 });
    for (const el of canvasSlide(deck).elements) expect(isInside(elementBounds(el), { w: 660, h: 220 })).toBe(true);
    const json = JSON.stringify(deck);
    expect(resizeScratchDeck(deck, { w: 660, h: 220 })).toBe(false);
    expect(JSON.stringify(deck)).toBe(json);
  });

  it('pulls strays back after a drag', () => {
    const deck = createScratchDeck('wide');
    const el = placeOnCanvas(deck, newShape('rect', canvasSizeOf(deck)));
    el.x = -9000;
    expect(clampDeckElements(deck)).toBe(1);
    expect(el.x + el.w).toBeGreaterThan(0);
  });
});

describe('canvas elements', () => {
  const size = { w: 640, h: 360 };

  it('creates shapes with readable defaults and proportional boxes on every ratio', () => {
    for (const preset of ['rect', 'roundRect', 'ellipse', 'diamond', 'triangle', 'star5', 'callout', 'rightArrow', 'leftArrow', 'upArrow', 'downArrow'] as const) {
      for (const canvas of [{ w: 660, h: 220 }, size, { w: 560, h: 420 }, { w: 460, h: 460 }]) {
        const shape = newShape(preset, canvas);
        expect(shape.w).toBeGreaterThanOrEqual(40);
        expect(shape.h).toBeGreaterThanOrEqual(30);
        expect(shape.w).toBeLessThan(canvas.w);
        expect(shape.h).toBeLessThan(canvas.h);
        expect(shape.fill).toBe('#2563EB');
      }
    }
  });

  it('draws lines and line arrows without fill', () => {
    for (const preset of ['line', 'arrowLine'] as const) {
      const line = newShape(preset, size);
      expect(isLinePreset(preset)).toBe(true);
      expect(line.fill).toBe('none');
      expect(line.strokeWidth).toBeGreaterThanOrEqual(2);
      expect(defaultShapeBox(preset, size).h).toBeLessThanOrEqual(40);
    }
    expect(isLinePreset('rect')).toBe(false);
  });

  it('creates a text box with the translated placeholder and body-size text', () => {
    const text = newTextBox(size, '텍스트 입력');
    expect(text.paragraphs[0].runs[0].text).toBe('텍스트 입력');
    expect(text.paragraphs[0].runs[0].fontSize).toBe(18);
    expect(text.verticalAlign).toBe('middle');
  });

  it('scales a picture down to the canvas but never up', () => {
    const big = newPicture('data:image/png;base64,AAAA', 'image/png', { width: 4000, height: 2000 }, size);
    expect(big.w).toBeLessThanOrEqual(size.w * 0.6 + 1);
    expect(big.w / big.h).toBeCloseTo(2, 1);
    const small = newPicture('data:image/png;base64,AAAA', 'image/png', { width: 50, height: 40 }, size);
    expect(small.w).toBe(50);
    const bad = newPicture('data:image/png;base64,AAAA', 'image/png', { width: 0, height: -3 }, size);
    expect(bad.w).toBeGreaterThanOrEqual(16);
  });

  it('adds charts from a neutral spec and applies edits in place', () => {
    const spec = { kind: 'doughnut' as const, title: 'T', categories: ['a', 'b'], series: [{ name: 's', values: [1, 2] }], legend: true };
    const chart = newChart(spec, size);
    expect(chart.chartType).toBe('doughnut'); // the slide model is exact for all six kinds since c1
    expect(chart.categories).toEqual(['a', 'b']);
    expect(chart.w).toBeLessThanOrEqual(460);
    expect(defaultChartBox({ w: 460, h: 460 }).h).toBeLessThanOrEqual(391);
    chart.x = 33;
    applyChartSpec(chart, { ...spec, kind: 'bar', categories: ['x'], series: [{ name: 'q', values: [9] }] });
    expect(chart.chartType).toBe('bar');
    expect(chart.categories).toEqual(['x']);
    expect(chart.x).toBe(33);
  });

  it('cascades new elements and stacks them on top', () => {
    const deck = createScratchDeck('wide');
    const a = placeOnCanvas(deck, newShape('rect', size));
    const b = placeOnCanvas(deck, newShape('rect', size));
    expect(b.zIndex).toBeGreaterThan(a.zIndex);
    expect(b.x === a.x && b.y === a.y).toBe(false);
    const stays = newShape('rect', size);
    stays.x = 11;
    stays.y = 12;
    placeOnCanvas(deck, stays, { place: false });
    expect([stays.x, stays.y]).toEqual([11, 12]);
    const p = cascadePosition(size, { w: 100, h: 50 }, 40);
    expect(Number.isFinite(p.x) && Number.isFinite(p.y)).toBe(true);
  });

  it('removes, finds and nudges', () => {
    const deck = createScratchDeck('wide');
    const el = placeOnCanvas(deck, newShape('rect', size));
    const x = el.x;
    expect(findElement(deck, el.id)).toBe(el);
    expect(findElement(deck, null)).toBeNull();
    expect(nudgeElement(deck, el.id, 5, -3)).toBe(true);
    expect(el.x).toBe(x + 5);
    expect(nudgeElement(deck, el.id, 0, 0)).toBe(false);
    expect(nudgeElement(deck, 'missing', 1, 1)).toBe(false);
    el.locked = true;
    expect(nudgeElement(deck, el.id, 1, 1)).toBe(false);
    expect(removeElement(deck, el.id)).toBe(true);
    expect(removeElement(deck, el.id)).toBe(false);
  });

  it('clones deeply so undo snapshots cannot alias', () => {
    const deck = createScratchDeck('wide');
    placeOnCanvas(deck, newShape('rect', size));
    const copy = cloneDeck(deck);
    canvasSlide(copy).elements[0].x = 999;
    expect(canvasSlide(deck).elements[0].x).not.toBe(999);
  });
});
