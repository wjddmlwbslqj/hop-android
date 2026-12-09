import { describe, expect, it } from 'vitest';
import type { ChartSpec } from '../../charts/chart-spec';
import { decodeGraphicSpec, encodeGraphicSpec } from '../../host/graphic-spec/graphic-spec-codec';
import { chartSummary, diagramSummary, diagramTexts } from './canvas-alt-text';
import { CHART_CANVAS, chartLikeToSpec, chartToGraphicSpec, graphicSpecToChart, hasChartData } from './canvas-chart-spec';
import { createScratchDeck } from './canvas-deck';
import { newShape, newTextBox, placeOnCanvas } from './canvas-elements';
import { choosePngScale, DOC_RASTER_LIMITS, TARGET_SCALE } from './canvas-raster';

const CHART: ChartSpec = {
  kind: 'pie',
  title: '점유율',
  categories: ['A', 'B', 'C'],
  series: [{ name: '2025', values: [30, 50, 20], color: '#2563EB' }],
  legend: true,
};

describe('chart-only carrier', () => {
  it('round trips a chart through the carrier text', () => {
    const spec = chartToGraphicSpec(CHART);
    expect(spec.kind).toBe('chart');
    expect(spec.canvas.w).toBe(CHART_CANVAS.w);
    const decoded = decodeGraphicSpec(encodeGraphicSpec(spec, 'chart'));
    expect(decoded).not.toBeNull();
    const chart = graphicSpecToChart(decoded!);
    expect(chart?.kind).toBe('pie');
    expect(chart?.title).toBe('점유율');
    expect(chart?.series[0].values).toEqual([30, 50, 20]);
    expect(chart?.series[0].color).toBe('#2563EB');
  });

  it('rejects diagrams, empty charts and several elements', () => {
    const diagram = { ...chartToGraphicSpec(CHART), kind: 'diagram' as const };
    expect(graphicSpecToChart(diagram)).toBeNull();
    expect(graphicSpecToChart({ ...chartToGraphicSpec(CHART), elements: [] })).toBeNull();
    expect(graphicSpecToChart({ ...chartToGraphicSpec(CHART), elements: [{}, {}] })).toBeNull();
    expect(graphicSpecToChart({ ...chartToGraphicSpec(CHART), elements: [{ kind: 'bogus' }] })).toBeNull();
    expect(graphicSpecToChart({ ...chartToGraphicSpec(CHART), elements: [{ kind: 'column', categories: [], series: [] }] })).toBeNull();
    expect(hasChartData({ ...CHART, series: [] })).toBe(false);
  });

  it('adapts hub chart payloads and refuses garbage', () => {
    const spec = chartLikeToSpec({ kind: 'column', title: 't', categories: ['x', 'y'], series: [{ name: 's', values: [1, Number.NaN] }], showLegend: false });
    expect(spec?.kind).toBe('column');
    expect(spec?.legend).toBe(false);
    expect(spec?.series[0].values).toEqual([1, 0]);
    expect(chartLikeToSpec({ kind: 'radar' as never, categories: [], series: [] })).toBeNull();
    expect(chartLikeToSpec(null as never)).toBeNull();
  });
});

describe('picture description summary', () => {
  it('lists words of the diagram in stacking order', () => {
    const deck = createScratchDeck('wide');
    const a = newShape('rect', deck.slides[0].elements.length ? { w: 640, h: 360 } : { w: 640, h: 360 });
    a.paragraphs = [{ runs: [{ text: '시작' }] }];
    placeOnCanvas(deck, a);
    placeOnCanvas(deck, newTextBox({ w: 640, h: 360 }, '끝'));
    const els = deck.slides[0].elements;
    expect(diagramTexts(els)).toEqual(['시작', '끝']);
    expect(diagramSummary('도식', els)).toBe('도식: 시작 · 끝');
    expect(diagramSummary('도식', [])).toBe('도식');
  });

  it('clips long words and the number of snippets', () => {
    const deck = createScratchDeck('wide');
    for (let i = 0; i < 20; i += 1) placeOnCanvas(deck, newTextBox({ w: 640, h: 360 }, `${i} ${'가'.repeat(100)}`));
    const texts = diagramTexts(deck.slides[0].elements);
    expect(texts).toHaveLength(6);
    expect(texts[0].length).toBeLessThanOrEqual(28);
  });

  it('summarizes charts by title, then series', () => {
    expect(chartSummary('Chart', CHART)).toBe('Chart: 점유율');
    expect(chartSummary('Chart', { ...CHART, title: undefined })).toBe('Chart: 2025');
    expect(chartSummary('Chart', { ...CHART, title: undefined, series: [] })).toBe('Chart');
  });
});

describe('document raster budget', () => {
  it('renders presets at the full target scale', () => {
    for (const size of [{ w: 660, h: 220 }, { w: 640, h: 360 }, { w: 560, h: 420 }, { w: 460, h: 460 }]) {
      expect(choosePngScale(size)).toBe(TARGET_SCALE);
    }
  });

  it('reduces the scale for oversized canvases so pixels stay in budget', () => {
    const scale = choosePngScale({ w: 1600, h: 1600 });
    expect(scale).toBeLessThan(TARGET_SCALE);
    expect(1600 * scale * 1600 * scale).toBeLessThanOrEqual(DOC_RASTER_LIMITS.maxPixels + 1);
    expect(1600 * scale).toBeLessThanOrEqual(DOC_RASTER_LIMITS.maxSide + 0.5);
  });

  it('handles invalid sizes', () => {
    expect(choosePngScale({ w: 0, h: 10 })).toBe(1);
    expect(choosePngScale({ w: Number.NaN, h: 10 })).toBe(1);
  });
});
