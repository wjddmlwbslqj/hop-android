import { describe, expect, it } from 'vitest';
import { svgWellFormedError } from '../test-support/svg-wellformed';
import { CHART_KINDS, type ChartKind, type ChartSpec } from './chart-spec';
import { buildChartSvgMarkup, buildChartSvgParts } from './chart-svg-markup';
import { CHART_PALETTE } from './chart-palette';

const base: ChartSpec = {
  kind: 'column',
  title: 'Quarterly',
  categories: ['Q1', 'Q2', 'Q3', 'Q4'],
  series: [
    { name: 'Target', values: [120, 145, 170, 210], color: '#D24726' },
    { name: 'Actual', values: [132, 160, 185, 228], color: '#2563EB' },
  ],
  legend: true,
};

const count = (haystack: string, needle: RegExp) => (haystack.match(needle) ?? []).length;

describe('buildChartSvgMarkup', () => {
  it.each(CHART_KINDS)('produces a well formed, self-contained svg for %s', (kind: ChartKind) => {
    const svg = buildChartSvgMarkup({ ...base, kind }, { width: 460, height: 300 });
    expect(svgWellFormedError(svg)).toBeNull();
    expect(svg.startsWith('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 460 300" width="100%" height="100%"')).toBe(true);
    expect(svg).not.toMatch(/foreignObject|<script|<image|href=/i);
    expect(svg).toContain('Quarterly');
  });

  it('draws one rect per value for column and bar charts (+frame +legend swatches)', () => {
    for (const kind of ['column', 'bar'] as const) {
      const svg = buildChartSvgMarkup({ ...base, kind }, { width: 460, height: 300 });
      // 1 frame + 8 bars + 2 legend swatches
      expect(count(svg, /<rect /g)).toBe(1 + 8 + 2);
    }
  });

  it('keeps the legacy frame geometry of the slide column chart and snaps the value axis to nice ticks', () => {
    const svg = buildChartSvgMarkup(base, { width: 460, height: 300 });
    // legacy: padL 42, plotTop = 28 + 6, plotH = 300 - 28 - 24 - 24 = 224, bottom = 258
    expect(svg).toContain('<line x1="42" y1="34" x2="444" y2="34" stroke="#E2E8F0"/>');
    // data max 228 -> nice axis 0..250 in 50s (legacy printed 228/171/114/57/0)
    for (const tick of ['250', '200', '150', '100', '50', '0']) expect(svg).toContain(`>${tick}</text>`);
    expect(svg).not.toContain('>228</text>');
    // legacy bar: stepW = 402/4 = 100.5, barW = min(26, 100.5*0.72/2) = 26, rect width = 24, rx 2
    expect(svg).toMatch(/<rect x="[\d.]+" y="[\d.]+" width="24" height="[\d.]+" fill="#D24726" rx="2"\/>/);
    // legend centered like the original (slot 110, y = h - 14)
    expect(svg).toContain('<rect x="120" y="279" width="9" height="9" fill="#D24726" rx="2"/>');
  });

  it('draws line markers per point and an area polygon', () => {
    const line = buildChartSvgMarkup({ ...base, kind: 'line' }, { width: 460, height: 300 });
    expect(count(line, /<circle /g)).toBe(8);
    expect(count(line, /<polyline /g)).toBe(2);
    const area = buildChartSvgMarkup({ ...base, kind: 'area' }, { width: 460, height: 300 });
    expect(count(area, /<polygon /g)).toBe(2);
    expect(area).toContain('fill-opacity="0.2"');
  });

  it('draws one path per slice for pie and doughnut, legend lists categories', () => {
    const pie = buildChartSvgMarkup({ ...base, kind: 'pie' }, { width: 460, height: 300 });
    expect(count(pie, /<path /g)).toBe(4);
    expect(pie).toContain('>Q3</text>');
    const doughnut = buildChartSvgMarkup({ ...base, kind: 'doughnut' }, { width: 460, height: 300 });
    expect(count(doughnut, /<path /g)).toBe(4);
    expect(doughnut).toMatch(/ A\d+(\.\d+)?,\d+(\.\d+)? 0 [01],0 /);
  });

  it('renders a single non-zero pie slice as a full circle instead of a degenerate arc', () => {
    const svg = buildChartSvgMarkup({ kind: 'pie', categories: ['a', 'b'], series: [{ name: 's', values: [5, 0] }] }, { width: 300, height: 220 });
    expect(count(svg, /<path /g)).toBe(0);
    expect(svg).toMatch(new RegExp(`<circle cx="150" cy="[\\d.]+" r="[\\d.]+" fill="${CHART_PALETTE[0]}"`));
  });

  it('escapes every text node and attribute', () => {
    const svg = buildChartSvgMarkup(
      {
        kind: 'column',
        title: '<img src=x onerror=alert(1)> & "q"',
        categories: ['<a&"b>', "a'b"],
        series: [{ name: '"><rect/>', values: [1, 2], color: '"><script>alert(1)</script>' }],
      },
      { width: 400, height: 260 },
    );
    expect(svgWellFormedError(svg)).toBeNull();
    expect(svg).not.toContain('<script');
    expect(svg).not.toContain('<img');
    expect(svg).toContain('&lt;img src=x onerror=alert(1)&gt; &amp; &quot;q&quot;');
    expect(svg).toContain('&lt;a&amp;&quot;b&gt;');
    expect(svg).toContain('a&apos;b');
  });

  it('never lets hostile colors reach the markup', () => {
    const hostile = ['url(javascript:alert(1))', 'red; fill: blue', '#12', 'var(--x)', '</svg>', 'calc(1px)', 'rgb(1,2,3);'];
    const svg = buildChartSvgMarkup(
      { kind: 'column', categories: ['a'], series: hostile.map((color, i) => ({ name: `s${i}`, values: [i + 1], color })) },
      { width: 480, height: 300 },
    );
    expect(svgWellFormedError(svg)).toBeNull();
    for (const bad of ['javascript', 'var(', 'calc(', 'blue', ';']) expect(svg).not.toContain(bad);
    expect(svg).toContain(`fill="${CHART_PALETTE[0]}"`);
  });

  it('survives empty series, empty categories and NaN values', () => {
    const empty = buildChartSvgMarkup({ kind: 'line', categories: [], series: [] }, { width: 300, height: 200 });
    expect(svgWellFormedError(empty)).toBeNull();
    const nan = buildChartSvgMarkup(
      { kind: 'bar', categories: ['a', 'b'], series: [{ name: 's', values: [Number.NaN, Number.POSITIVE_INFINITY] }] },
      { width: 300, height: 200 },
    );
    expect(svgWellFormedError(nan)).toBeNull();
    expect(nan).not.toMatch(/NaN|Infinity/);
    const zeros = buildChartSvgMarkup({ kind: 'pie', categories: ['a'], series: [{ name: 's', values: [0] }] }, { width: 300, height: 200 });
    expect(svgWellFormedError(zeros)).toBeNull();
    expect(zeros).not.toMatch(/NaN|Infinity/);
  });

  it('handles negative values with a zero baseline in every axis chart', () => {
    for (const kind of ['column', 'bar', 'line', 'area'] as const) {
      const svg = buildChartSvgMarkup(
        { kind, categories: ['a', 'b', 'c'], series: [{ name: 's', values: [-10, 5, 20] }], legend: false },
        { width: 400, height: 260 },
      );
      expect(svgWellFormedError(svg)).toBeNull();
      expect(svg).not.toMatch(/NaN|Infinity|="-\d/); // no negative rect sizes/coordinates
      expect(svg).toContain('stroke="#94A3B8"'); // zero line
      expect(svg).toContain('>-10</text>');
    }
  });

  it('uses fractional axes for small values instead of the legacy 0..1 axis', () => {
    const svg = buildChartSvgMarkup(
      { kind: 'column', categories: ['a'], series: [{ name: 's', values: [0.4] }], legend: false },
      { width: 400, height: 260 },
    );
    expect(svg).toContain('>0.4</text>');
    expect(svg).toContain('>0.2</text>');
  });

  it('applies numeric render size, font stack and omitText', () => {
    const parts = buildChartSvgParts(base, { width: 460, height: 300, renderWidth: 1380.2, renderHeight: 900, omitText: true });
    expect(parts.markup).toContain('width="1381" height="900"');
    expect(parts.markup).toContain("font-family=\"'맑은 고딕',");
    expect(parts.markup).not.toContain('<text');
    expect(parts.texts.map((t) => t.text)).toContain('Quarterly');
    expect(parts.viewWidth).toBe(460);
    const inherit = buildChartSvgMarkup(base, { width: 460, height: 300, fontFamily: null });
    expect(inherit).not.toContain('font-family');
  });

  it('clamps tiny sizes to the legacy minimum viewBox and supports frameless output', () => {
    const svg = buildChartSvgMarkup(base, { width: 10, height: 10, frame: false });
    expect(svg).toContain('viewBox="0 0 180 120"');
    expect(svg).not.toContain('rx="6"');
  });

  it('wraps long legends into several rows without NaN', () => {
    const categories = Array.from({ length: 12 }, (_v, i) => `cat${i}`);
    const svg = buildChartSvgMarkup({ kind: 'pie', categories, series: [{ name: 's', values: categories.map((_c, i) => i + 1) }] }, { width: 300, height: 260 });
    expect(svgWellFormedError(svg)).toBeNull();
    expect(count(svg, /<rect /g)).toBe(1 + 12);
  });

  it('truncates labels by code point, not UTF-16 unit', () => {
    const svg = buildChartSvgMarkup(
      { kind: 'column', categories: ['😀😀😀😀😀😀😀😀😀😀'], series: [{ name: 's', values: [1] }], legend: false },
      { width: 300, height: 200 },
    );
    expect(svgWellFormedError(svg)).toBeNull();
    expect(svg).toContain('>😀😀😀😀😀😀😀😀</text>');
  });

  it('keeps Korean text intact', () => {
    const svg = buildChartSvgMarkup({ ...base, title: '분기별 성과 추이', categories: ['1분기', '2분기', '3분기', '4분기'] }, { width: 460, height: 300 });
    expect(svg).toContain('분기별 성과 추이');
    expect(svg).toContain('>1분기</text>');
  });
});
