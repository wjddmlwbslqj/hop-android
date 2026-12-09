import { describe, expect, it } from 'vitest';
import {
  decodeGraphicSpec,
  encodeGraphicSpec,
  MAX_CARRIER_CHARS,
  validateGraphicSpec,
  type GraphicSpec,
} from '../../host/graphic-spec/graphic-spec-codec';
import { canvasBackgroundOf, canvasSlide, createScratchDeck } from './canvas-deck';
import { newChart, newShape, newTextBox, placeOnCanvas } from './canvas-elements';
import { compactElements, reviveElement, reviveElements } from './canvas-revive';
import { decideCarrier, deckToGraphicSpec, graphicSpecToDeck } from './canvas-spec';
import { MAX_CANVAS_ELEMENTS } from './canvas-deck';

const SIZE = { w: 640, h: 360 };

function sampleDeck(count: number, background: 'white' | 'transparent' = 'white') {
  const deck = createScratchDeck('wide', { background });
  const presets = ['rect', 'roundRect', 'ellipse', 'diamond', 'triangle', 'star5', 'callout', 'rightArrow', 'arrowLine', 'line'] as const;
  for (let i = 0; i < count; i += 1) {
    if (i % 4 === 3) {
      const text = newTextBox(SIZE, `메모 ${i} 한글`);
      placeOnCanvas(deck, text);
    } else {
      const shape = newShape(presets[i % presets.length], SIZE);
      shape.paragraphs = [{ runs: [{ text: `단계 ${i}`, fontSize: 16, bold: i % 2 === 0, color: '#FFFFFF' }], align: 'center' }];
      shape.x = 10 + ((i * 37) % 500);
      shape.y = 10 + ((i * 23) % 280);
      shape.rotation = (i * 15) % 90;
      placeOnCanvas(deck, shape, { place: false });
    }
  }
  return deck;
}

describe('canvas spec round trip', () => {
  it('turns a deck into a valid diagram spec with the canvas label and no ids', () => {
    const deck = sampleDeck(5);
    const spec = deckToGraphicSpec(deck);
    expect(validateGraphicSpec(spec)).not.toBeNull();
    expect(spec.kind).toBe('diagram');
    expect(spec.canvas).toEqual({ w: 640, h: 360, ratio: '16:9' });
    const json = JSON.stringify(spec);
    expect(json).not.toContain('"id"');
    expect(json).not.toContain('"zIndex"');
    expect(json).not.toContain('"animation"');
  });

  it('records a transparent background only when set', () => {
    expect(deckToGraphicSpec(sampleDeck(1)).canvas.bg).toBeUndefined();
    const spec = deckToGraphicSpec(sampleDeck(1, 'transparent'));
    expect(spec.canvas.bg).toBe('transparent');
    expect(canvasBackgroundOf(graphicSpecToDeck(spec)!)).toBe('transparent');
  });

  it('labels a non-preset canvas custom', () => {
    const deck = createScratchDeck({ w: 500, h: 300 });
    expect(deckToGraphicSpec(deck).canvas.ratio).toBe('custom');
  });

  it('is stable: deck -> spec -> deck -> spec is identical', () => {
    for (const count of [0, 1, 7, 40]) {
      const first = deckToGraphicSpec(sampleDeck(count));
      const revived = graphicSpecToDeck(first);
      expect(revived).not.toBeNull();
      expect(JSON.stringify(deckToGraphicSpec(revived!))).toBe(JSON.stringify(first));
      expect(canvasSlide(revived!).elements).toHaveLength(count);
    }
  });

  it('keeps stacking order and text', () => {
    const deck = sampleDeck(6);
    const back = canvasSlide(deck).elements[0];
    back.zIndex = 99;
    const revived = graphicSpecToDeck(deckToGraphicSpec(deck))!;
    const els = canvasSlide(revived).elements;
    expect(els[els.length - 1].kind).toBe(back.kind);
    expect(els.map((e) => e.zIndex)).toEqual([1, 2, 3, 4, 5, 6]);
    const texts = els.flatMap((e) => (e.kind === 'shape' || e.kind === 'text' ? e.paragraphs.map((p) => p.runs.map((r) => r.text).join('')) : []));
    expect(texts.some((t) => t.includes('한글'))).toBe(true);
  });

  it('survives encode/decode through the carrier for a 40-element canvas', () => {
    const spec = deckToGraphicSpec(sampleDeck(40));
    const text = encodeGraphicSpec(spec, '도식');
    expect(text).not.toBeNull();
    expect(text!.length).toBeLessThan(MAX_CARRIER_CHARS);
    const decoded = decodeGraphicSpec(text);
    expect(decoded).toEqual(spec);
    expect(JSON.stringify(deckToGraphicSpec(graphicSpecToDeck(decoded!)!))).toBe(JSON.stringify(spec));
  });

  it('keeps charts inside a diagram', () => {
    const deck = createScratchDeck('wide');
    placeOnCanvas(deck, newChart({ kind: 'column', title: '매출', categories: ['1분기', '2분기'], series: [{ name: 'A', values: [3, 5], color: '#D24726' }], legend: true }, SIZE));
    const revived = graphicSpecToDeck(deckToGraphicSpec(deck))!;
    const chart = canvasSlide(revived).elements[0];
    expect(chart.kind).toBe('chart');
    if (chart.kind === 'chart') {
      expect(chart.title).toBe('매출');
      expect(chart.categories).toEqual(['1분기', '2분기']);
      expect(chart.series[0].values).toEqual([3, 5]);
    }
  });

  it('refuses chart specs and clamps hostile canvases', () => {
    const chart: GraphicSpec = { v: 1, kind: 'chart', canvas: { w: 640, h: 380, ratio: 'chart' }, elements: [], createdBy: 'hop' };
    expect(graphicSpecToDeck(chart)).toBeNull();
    const huge: GraphicSpec = { v: 1, kind: 'diagram', canvas: { w: 19000, h: 5, ratio: 'x' }, elements: [], createdBy: 'hop' };
    const deck = graphicSpecToDeck(huge)!;
    expect(deck.slideWidthPt).toBe(1600);
    expect(deck.slideHeightPt).toBe(120);
  });
});

describe('canvas element revival is hostile-input safe', () => {
  it('drops unknown kinds, tables, non-objects and unknown presets', () => {
    const out = reviveElements([
      null, 5, 'x', [], { kind: 'table', rows: [] }, { kind: 'script' }, { kind: 'shape', preset: 'evil' },
      { kind: 'shape', preset: 'rect', x: 1, y: 2, w: 30, h: 20 },
    ]);
    expect(out).toHaveLength(1);
    expect(out[0].kind).toBe('shape');
    expect(reviveElements('nope')).toEqual([]);
    expect(reviveElements(undefined)).toEqual([]);
  });

  it('clamps numbers and rejects non-finite values', () => {
    const el = reviveElement({ kind: 'shape', preset: 'rect', x: 1e12, y: -1e12, w: 1e9, h: -4, rotation: 99999, opacity: 7, strokeWidth: 1e6 }, 0)!;
    expect(el.x).toBe(4000);
    expect(el.y).toBe(-4000);
    expect(el.w).toBe(4000);
    expect(el.h).toBe(1);
    expect(el.rotation).toBe(360);
    expect(el.opacity).toBe(1);
    if (el.kind === 'shape') expect(el.strokeWidth).toBe(50);
    const nan = reviveElement({ kind: 'text', x: 'a', y: null, w: Number.NaN, h: Infinity }, 0)!;
    expect([nan.x, nan.y]).toEqual([0, 0]);
    expect(Number.isFinite(nan.w) && Number.isFinite(nan.h)).toBe(true);
  });

  it('rejects unsafe colors, css injection and odd font names', () => {
    const el = reviveElement({
      kind: 'shape', preset: 'rect', fill: 'url(javascript:1)', stroke: 'red;x:y',
      paragraphs: [{ runs: [{ text: 'a', color: 'expression(1)', fontFamily: '"><script>', fontSize: 1e6 }] }],
    }, 0)!;
    if (el.kind !== 'shape') throw new Error('shape expected');
    expect(el.fill).toBe('#94A3B8');
    expect(el.stroke).toBe('#334155');
    const run = el.paragraphs[0].runs[0];
    expect(run.color).toBeUndefined();
    expect(run.fontFamily).toBeUndefined();
    expect(run.fontSize).toBe(400);
  });

  it('only keeps small inline raster pictures', () => {
    const ok = 'data:image/png;base64,iVBORw0KGgo=';
    expect(reviveElement({ kind: 'image', dataUrl: ok, w: 10, h: 10 }, 0)?.kind).toBe('image');
    for (const bad of [
      'data:image/svg+xml;base64,PHN2Zz4=', 'https://evil.example/x.png', 'javascript:alert(1)',
      'data:image/png;base64,' + 'A'.repeat(30000), 'data:image/png,<svg onload=1>', 42, undefined,
    ]) {
      expect(reviveElement({ kind: 'image', dataUrl: bad }, 0)).toBeNull();
    }
  });

  it('strips control characters and limits text sizes', () => {
    const el = reviveElement({ kind: 'text', name: 'a'.repeat(500), paragraphs: [{ runs: [{ text: 'hi\u0000\u0007there' + 'x'.repeat(9000) }] }] }, 0)!;
    if (el.kind !== 'text') throw new Error('text expected');
    expect(el.name.length).toBeLessThanOrEqual(80);
    const text = el.paragraphs[0].runs[0].text;
    expect(text.startsWith('hithere')).toBe(true);
    expect(text.length).toBeLessThanOrEqual(4000);
  });

  it('caps counts of paragraphs, runs and elements', () => {
    const manyRuns = { kind: 'text', paragraphs: Array.from({ length: 500 }, () => ({ runs: Array.from({ length: 500 }, () => ({ text: 'a' })) })) };
    const el = reviveElement(manyRuns, 0)!;
    if (el.kind !== 'text') throw new Error('text expected');
    expect(el.paragraphs.length).toBeLessThanOrEqual(60);
    expect(el.paragraphs[0].runs.length).toBeLessThanOrEqual(40);
    const many = reviveElements(Array.from({ length: 5000 }, () => ({ kind: 'shape', preset: 'rect' })));
    expect(many).toHaveLength(MAX_CANVAS_ELEMENTS);
  });

  it('does not copy prototype-polluting keys', () => {
    const el = reviveElement(JSON.parse('{"kind":"shape","preset":"rect","__proto__":{"polluted":1},"constructor":{"x":1}}'), 0)!;
    expect((el as unknown as Record<string, unknown>).polluted).toBeUndefined();
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
  });

  it('revives a hostile chart through the strict chart parser', () => {
    const chart = reviveElement({ kind: 'chart', chartType: 'nope', categories: [], series: [] }, 0);
    expect(chart).toBeNull();
    const good = reviveElement({ kind: 'chart', chartType: 'line', categories: ['a'], series: [{ name: 's', values: ['x', 4] }] }, 0)!;
    if (good.kind !== 'chart') throw new Error('chart expected');
    expect(good.series[0].values).toEqual([0, 4]);
    expect(good.categories).toEqual(['a', '2']);
  });

  it('compacts only what revival cannot restore and skips tables', () => {
    const deck = sampleDeck(3);
    const compact = compactElements(canvasSlide(deck).elements);
    expect(compact).toHaveLength(3);
    for (const item of compact) {
      expect(item).not.toHaveProperty('id');
      expect(item).not.toHaveProperty('name');
    }
  });
});

describe('carrier decision', () => {
  it('carries a normal canvas and reports size problems', () => {
    const ok = decideCarrier(deckToGraphicSpec(sampleDeck(12)), '도식');
    expect(ok.carrier).toBe(true);
    if (ok.carrier) expect(ok.text).toContain('HOP-GRAPHIC/1:');
    const deck = createScratchDeck('wide');
    for (let i = 0; i < MAX_CANVAS_ELEMENTS; i += 1) {
      const noise = Array.from({ length: 200 }, () => Math.floor(Math.random() * 36).toString(36)).join('');
      placeOnCanvas(deck, newTextBox(SIZE, noise));
    }
    const big = decideCarrier(deckToGraphicSpec(deck));
    expect(big.carrier).toBe(false);
    if (!big.carrier) expect(big.reason).toBe('too-large');
  });

  it('flags invalid specs', () => {
    const bad = { v: 2 } as unknown as GraphicSpec;
    const result = decideCarrier(bad);
    expect(result.carrier).toBe(false);
    if (!result.carrier) expect(result.reason).toBe('invalid-spec');
  });
});
