import { describe, expect, it } from 'vitest';
import { createChartElement, createShapeElement, type ShapeElement, type ShapePreset } from '../model/slide-model';
import { getSlideTheme } from '../model/themes';
import { svgWellFormedError } from '../../test-support/svg-wellformed';
import { buildChartElementSvgMarkup, buildChartElementSvgParts, buildShapeSvgMarkup } from './slide-svg-markup';

const theme = getSlideTheme('clean');
const PRESETS: ShapePreset[] = ['rect', 'roundRect', 'ellipse', 'triangle', 'diamond', 'rightArrow', 'leftArrow', 'upArrow', 'downArrow', 'star5', 'callout', 'line', 'arrowLine'];

function shape(preset: ShapePreset, extra: Partial<ShapeElement> = {}): ShapeElement {
  return createShapeElement(preset, theme, { w: 180, h: 120, ...extra });
}

function pointCount(svg: string): number {
  const m = /points="([^"]+)"/.exec(svg);
  return m ? m[1].trim().split(/\s+/).length : 0;
}

describe('buildShapeSvgMarkup', () => {
  it.each(PRESETS)('is well formed and non-empty for %s', (preset) => {
    const svg = buildShapeSvgMarkup(shape(preset), 'main-shp-1');
    expect(svgWellFormedError(svg)).toBeNull();
    expect(svg.startsWith('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 180 120" width="100%" height="100%" preserveAspectRatio="none">')).toBe(true);
    expect(svg).not.toMatch(/foreignObject|<script|<text/);
  });

  it('draws the documented polygon geometry per preset', () => {
    expect(pointCount(buildShapeSvgMarkup(shape('star5'), 'a'))).toBe(10);
    for (const preset of ['rightArrow', 'leftArrow', 'upArrow', 'downArrow'] as const) {
      expect(pointCount(buildShapeSvgMarkup(shape(preset), 'a'))).toBe(7);
    }
    expect(pointCount(buildShapeSvgMarkup(shape('triangle'), 'a'))).toBe(3);
    expect(pointCount(buildShapeSvgMarkup(shape('diamond'), 'a'))).toBe(4);
    expect(buildShapeSvgMarkup(shape('callout'), 'a')).toMatch(/<path d="M[^"]+ Z"/);
    expect(buildShapeSvgMarkup(shape('ellipse'), 'a')).toContain('<ellipse cx="90" cy="60"');
    expect(buildShapeSvgMarkup(shape('roundRect'), 'a')).toMatch(/<rect [^>]*rx="18" ry="18"/);
  });

  it('keeps the legacy right-arrow vertices', () => {
    // pad = max(1, 1.5/2) = 1; iw = 178; head x = 180 - 1 - 178 * 0.34 = 118.48
    const svg = buildShapeSvgMarkup(shape('rightArrow'), 'a');
    expect(svg).toContain('points="1,33.6 118.48,33.6 118.48,1 179,60 118.48,119 118.48,86.4 1,86.4"');
  });

  it('adds a marker with matching ids for arrowLine and none for line', () => {
    const arrow = buildShapeSvgMarkup(shape('arrowLine'), 'my uid/1');
    expect(arrow).toContain('<marker id="arr-my_uid_1"');
    expect(arrow).toContain('marker-end="url(#arr-my_uid_1)"');
    expect(buildShapeSvgMarkup(shape('line'), 'a')).not.toContain('marker');
  });

  it('emits a gradient referenced by the shape fill', () => {
    const svg = buildShapeSvgMarkup(shape('rect', { fillGradient: { from: '#112233', to: '#445566', angleDeg: 90 } }), 'uid-9');
    expect(svg).toContain('<linearGradient id="g-uid-9"');
    expect(svg).toContain('stop-color="#112233"');
    expect(svg).toContain('fill="url(#g-uid-9)"');
  });

  it('switches to numeric device size when asked', () => {
    const svg = buildShapeSvgMarkup(shape('rect'), 'a', { w: 540.2, h: 360 });
    expect(svg).toContain('width="541" height="360"');
    expect(svg).toContain('viewBox="0 0 180 120"');
  });

  it('applies the legacy minimum box and stroke handling', () => {
    const tiny = buildShapeSvgMarkup(shape('rect', { w: 2, h: 2 }), 'a');
    expect(tiny).toContain('viewBox="0 0 16 12"');
    const noStroke = buildShapeSvgMarkup(shape('rect', { stroke: 'none', strokeWidth: 0 }), 'a');
    expect(noStroke).toContain('stroke="none"');
    const noFill = buildShapeSvgMarkup(shape('ellipse', { fill: 'none' }), 'a');
    expect(noFill).toContain('fill="none"');
  });

  it('never lets hostile colors or ids reach the markup', () => {
    const svg = buildShapeSvgMarkup(
      shape('arrowLine', { stroke: '"/><script>alert(1)</script>', fill: 'url(javascript:1)' }),
      '"><script>',
    );
    expect(svgWellFormedError(svg)).toBeNull();
    expect(svg).not.toContain('<script');
    expect(svg).not.toContain('javascript');
    const filled = buildShapeSvgMarkup(shape('rect', { fill: 'red;stroke:blue', stroke: 'var(--x)', fillGradient: { from: 'x"y', to: '<>', angleDeg: 1 } }), 'a');
    expect(svgWellFormedError(filled)).toBeNull();
    expect(filled).not.toMatch(/var\(|x"y|<>/);
  });

  it('survives NaN geometry', () => {
    const svg = buildShapeSvgMarkup(shape('star5', { w: Number.NaN, h: Number.NaN }), 'a');
    expect(svgWellFormedError(svg)).toBeNull();
    expect(svg).not.toMatch(/NaN/);
    expect(svg).toContain('viewBox="0 0 16 12"');
  });
});

describe('buildChartElementSvgMarkup', () => {
  it('renders all four slide chart types through the shared chart renderer', () => {
    for (const type of ['column', 'bar', 'line', 'pie'] as const) {
      const svg = buildChartElementSvgMarkup(createChartElement(type, theme, 'ko'), undefined);
      expect(svgWellFormedError(svg)).toBeNull();
      expect(svg).toContain('분기별 성과 추이');
      expect(svg).toContain('viewBox="0 0 460 300"');
      expect(svg).not.toContain('font-family'); // inline DOM use inherits the page font
    }
  });

  it('adds numeric size + font stack for raster use and can leave text out', () => {
    const el = createChartElement('column', theme, 'en');
    const parts = buildChartElementSvgParts(el, { w: 1380, h: 900 }, true);
    expect(parts.markup).toContain('width="1380" height="900"');
    expect(parts.markup).toContain('font-family');
    expect(parts.markup).not.toContain('<text');
    expect(parts.texts.some((t) => t.text === 'Quarterly Performance')).toBe(true);
  });
});
