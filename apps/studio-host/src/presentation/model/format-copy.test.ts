import { describe, expect, it } from 'vitest';
import { THEME, chartEl, para, run, shapeEl, tableEl, textBox } from '../test-support/deck-fixtures';
import { applyElementStyle, canApplyElementStyle, pickElementStyle } from './format-copy';
import {
  createImageElement, createShapeElement, createTextElement, type ChartElement, type ImageElement, type ShapeElement, type TableElement,
  type TextElement,
} from './slide-model';

const fancy = (): TextElement => createTextElement({
  id: 'src', fill: '#FFF7ED', stroke: '#D24726', strokeWidth: 2, verticalAlign: 'middle', opacity: 0.8,
  paragraphs: [
    { align: 'center', bullet: 'number', lineHeight: 1.5, level: 2, runs: [run('굵게 ', { fontSize: 28, fontFamily: 'Pretendard', bold: true, italic: true, underline: true, strikethrough: true, color: '#7C3AED' }), run('둘째')] },
    para('둘째 문단'),
  ],
});

const plain = (): TextElement => textBox('dst', ['첫 문단', '둘째 문단'], { fill: '#E2E8F0', stroke: '#000000', strokeWidth: 5 }) as TextElement;

describe('pickElementStyle', () => {
  it('captures run, paragraph and box style from the lead run and is detached from the source', () => {
    const src = fancy();
    const style = pickElementStyle(src);
    expect(style.kind).toBe('text');
    expect(style.run).toEqual({ fontFamily: 'Pretendard', fontSize: 28, color: '#7C3AED', bold: true, italic: true, underline: true, strikethrough: true });
    expect(style.paragraph).toEqual({ align: 'center', bullet: 'number', lineHeight: 1.5, level: 2 });
    expect(style.box).toMatchObject({ fill: '#FFF7ED', stroke: '#D24726', strokeWidth: 2, verticalAlign: 'middle' });
    expect(style.opacity).toBe(0.8);
    src.paragraphs[0].runs[0].fontSize = 99;
    expect(style.run?.fontSize).toBe(28);
  });

  it('skips blank leading runs and handles text without paragraphs', () => {
    const blankFirst = createTextElement({ paragraphs: [para(''), para('본문', {})] });
    expect(pickElementStyle(blankFirst).run?.fontSize).toBe(18);
    const empty = createTextElement({ paragraphs: [] });
    expect(pickElementStyle(empty).run).toBeUndefined();
    expect(pickElementStyle(empty).paragraph).toBeUndefined();
  });

  it('treats none / zero-width strokes and none fills as absent', () => {
    const shape = createShapeElement('rect', THEME, { fill: 'none', stroke: 'none', strokeWidth: 0 });
    const box = pickElementStyle(shape).box!;
    expect(box.fill).toBeUndefined();
    expect(box.stroke).toBeUndefined();
    expect(box.strokeWidth).toBeUndefined();
  });

  it('captures table, chart and picture styles', () => {
    const table = tableEl('t', [['h1', 'h2'], ['a', 'b'], ['c', 'd'], ['e', 'f']]) as TableElement;
    const ts = pickElementStyle(table).table!;
    expect(ts).toMatchObject({ headerRow: true, stripedRows: true, borderColor: '#CBD5E1' });
    expect(ts.header).toMatchObject({ bold: true, fill: THEME.tableHeaderBg, color: THEME.tableHeaderText });
    expect(ts.body?.fill).toBe(THEME.surface);
    expect(ts.stripe?.fill).toBe(THEME.tableStripeBg);
    expect(pickElementStyle(chartEl('c') as ChartElement).chart).toEqual({ showLegend: true, colors: ['#D97706', '#2563EB'] });
    const img = createImageElement('data:image/png;base64,AAAA', 'image/png', { stroke: '#112233', strokeWidth: 3, opacity: 0.5 });
    expect(pickElementStyle(img)).toMatchObject({ kind: 'image', opacity: 0.5, image: { stroke: '#112233', strokeWidth: 3 } });
  });
});

describe('applyElementStyle: text and shapes', () => {
  it('paints every run and paragraph, keeping the text, ids and geometry', () => {
    const dst = plain();
    const out = applyElementStyle(dst, pickElementStyle(fancy())) as TextElement;
    expect(out).not.toBe(dst);
    expect(out.id).toBe('dst');
    expect([out.x, out.y, out.w, out.h, out.zIndex, out.name]).toEqual([dst.x, dst.y, dst.w, dst.h, dst.zIndex, dst.name]);
    expect(out.paragraphs.map((p) => p.runs.map((r) => r.text).join(''))).toEqual(['첫 문단', '둘째 문단']);
    for (const p of out.paragraphs) {
      expect(p).toMatchObject({ align: 'center', bullet: 'number', lineHeight: 1.5, level: 2 });
      expect(p.runs[0]).toMatchObject({ fontFamily: 'Pretendard', fontSize: 28, color: '#7C3AED', bold: true, italic: true, underline: true, strikethrough: true });
    }
    expect(out).toMatchObject({ fill: '#FFF7ED', stroke: '#D24726', strokeWidth: 2, verticalAlign: 'middle', opacity: 0.8 });
    // the destination is untouched
    expect(dst.paragraphs[0].runs[0].bold).toBeFalsy();
    expect(dst.stroke).toBe('#000000');
  });

  it('turns styles OFF too (literal copy) and drops indent levels and strokes the source does not have', () => {
    const styled = applyElementStyle(plain(), pickElementStyle(fancy()));
    const back = applyElementStyle(styled, pickElementStyle(plain())) as TextElement;
    expect(back.paragraphs[0].runs[0].bold).toBeUndefined();
    expect(back.paragraphs[0].runs[0].italic).toBeUndefined();
    expect(back.paragraphs[0].level).toBeUndefined();
    expect(back.paragraphs[0].align).toBe('left');
    const noLine = applyElementStyle(plain(), pickElementStyle(createTextElement({ paragraphs: [para('x')] }))) as TextElement;
    expect(noLine.stroke).toBeUndefined();
    expect(noLine.strokeWidth).toBeUndefined();
    expect(noLine.fill).toBeUndefined();
  });

  it('returns the very same element when nothing would change', () => {
    const el = plain();
    expect(applyElementStyle(el, pickElementStyle(el))).toBe(el);
    const once = applyElementStyle(plain(), pickElementStyle(fancy()));
    expect(applyElementStyle(once, pickElementStyle(fancy()))).toBe(once);
  });

  it('text <-> shape: shape gets fill/line/text style; gradient and shadow only travel shape to shape', () => {
    const shape = shapeEl('shp', '화살표') as ShapeElement;
    const toShape = applyElementStyle(shape, pickElementStyle(fancy())) as ShapeElement;
    expect(toShape).toMatchObject({ fill: '#FFF7ED', stroke: '#D24726', strokeWidth: 2, preset: 'rightArrow', shadow: false });
    expect(toShape.paragraphs[0].runs[0]).toMatchObject({ fontFamily: 'Pretendard', bold: true });
    const source = createShapeElement('ellipse', THEME, { fill: '#112233', fillGradient: { from: '#000000', to: '#FFFFFF', angleDeg: 45 }, shadow: true, stroke: 'none', strokeWidth: 0, text: '원' });
    const shapeToShape = applyElementStyle(shape, pickElementStyle(source)) as ShapeElement;
    expect(shapeToShape).toMatchObject({ fill: '#112233', fillGradient: { angleDeg: 45 }, shadow: true, stroke: 'none', strokeWidth: 0 });
    const shapeToText = applyElementStyle(plain(), pickElementStyle(source)) as TextElement;
    expect(shapeToText).toMatchObject({ fill: '#112233' });
    expect('fillGradient' in shapeToText).toBe(false);
    expect('shadow' in shapeToText).toBe(false);
  });

  it('lines only take a visible stroke, width, shadow and opacity', () => {
    const line = createShapeElement('arrowLine', THEME, { stroke: '#2563EB', strokeWidth: 3 });
    const out = applyElementStyle(line, pickElementStyle(fancy())) as ShapeElement;
    expect(out).toMatchObject({ stroke: '#D24726', strokeWidth: 2, fill: 'none', opacity: 0.8 });
    expect(out.paragraphs).toEqual([]);
    const unlined = applyElementStyle(line, pickElementStyle(createTextElement({ paragraphs: [para('x')] }))) as ShapeElement;
    expect(unlined.stroke).toBe('#2563EB');
    expect(unlined.strokeWidth).toBe(3);
  });

  it('copying from a line to a rectangle is literal (unfilled)', () => {
    const rect = createShapeElement('rect', THEME, { fill: '#123456' });
    const out = applyElementStyle(rect, pickElementStyle(createShapeElement('line', THEME, { stroke: '#FF0000', strokeWidth: 4 }))) as ShapeElement;
    expect(out).toMatchObject({ fill: 'none', stroke: '#FF0000', strokeWidth: 4 });
  });
});

describe('applyElementStyle: other kinds', () => {
  it('tables: border, flags and header / body / stripe looks, never the text or alignment of body cells', () => {
    const src = tableEl('s', [['A', 'B'], ['1', '2'], ['3', '4']]) as TableElement;
    src.rows[0].cells.forEach((c) => { c.fill = '#112233'; c.color = '#FFFFFF'; c.align = 'left'; });
    src.rows[1].cells.forEach((c) => { c.fill = '#FFFFFF'; c.color = '#222222'; c.bold = true; });
    src.rows[2].cells.forEach((c) => { c.fill = '#EEEEEE'; });
    src.borderColor = '#FF00FF';
    const dst = tableEl('d', [['x', 'y'], ['p', 'q'], ['r', 's'], ['t', 'u']]) as TableElement;
    dst.rows[2].cells[0].align = 'right';
    const out = applyElementStyle(dst, pickElementStyle(src)) as TableElement;
    expect(out.borderColor).toBe('#FF00FF');
    expect(out.rows[0].cells.map((c) => [c.fill, c.color, c.align, c.text])).toEqual([['#112233', '#FFFFFF', 'left', 'x'], ['#112233', '#FFFFFF', 'left', 'y']]);
    expect(out.rows[1].cells[0]).toMatchObject({ fill: '#FFFFFF', color: '#222222', bold: true, text: 'p' });
    expect(out.rows[2].cells[0]).toMatchObject({ fill: '#EEEEEE', align: 'right', text: 'r' });
    expect(out.rows[3].cells[0].fill).toBe('#FFFFFF');
    expect(out.rows[3].cells[0].bold).toBe(true);
    expect(dst.borderColor).toBe('#CBD5E1');
  });

  it('tables without a header row or stripes, and a one-row source', () => {
    const src = tableEl('s', [['A', 'B']]) as TableElement;
    src.headerRow = false;
    src.stripedRows = false;
    const dst = tableEl('d', [['x'], ['y'], ['z']]) as TableElement;
    const out = applyElementStyle(dst, pickElementStyle(src)) as TableElement;
    expect(out.headerRow).toBe(false);
    expect(new Set(out.rows.map((r) => r.cells[0].fill)).size).toBe(1);
  });

  it('charts take the legend flag and cycle series colours; pictures take border and opacity', () => {
    const src = chartEl('s') as ChartElement;
    src.showLegend = false;
    const dst = { ...(chartEl('d') as ChartElement), series: [...(chartEl('d') as ChartElement).series, { name: '셋째', color: '#000000', values: [1, 2] }] };
    const out = applyElementStyle(dst, pickElementStyle(src)) as ChartElement;
    expect(out.showLegend).toBe(false);
    expect(out.series.map((s) => s.color)).toEqual(['#D97706', '#2563EB', '#D97706']);
    expect(out.series[0].values).toEqual(dst.series[0].values);
    const img = createImageElement('data:image/png;base64,AAAA', 'image/png', { stroke: '#112233', strokeWidth: 3, opacity: 0.5 });
    const target = createImageElement('data:image/png;base64,BBBB', 'image/png', {});
    const painted = applyElementStyle(target, pickElementStyle(img)) as ImageElement;
    expect(painted).toMatchObject({ stroke: '#112233', strokeWidth: 3, opacity: 0.5, dataUrl: 'data:image/png;base64,BBBB' });
    expect(applyElementStyle(painted, pickElementStyle(target)) as ImageElement).toMatchObject({ opacity: 1 });
    expect('stroke' in (applyElementStyle(painted, pickElementStyle(target)) as ImageElement)).toBe(false);
  });

  it('refuses mismatched kinds and never throws on odd elements', () => {
    const table = tableEl('t', [['a']]);
    const text = plain();
    expect(canApplyElementStyle(text, pickElementStyle(table))).toBe(false);
    expect(applyElementStyle(text, pickElementStyle(table))).toBe(text);
    expect(applyElementStyle(table, pickElementStyle(text))).toBe(table);
    expect(canApplyElementStyle(shapeEl('s', 'x'), pickElementStyle(text))).toBe(true);
    const odd = createTextElement({ paragraphs: [{ runs: [] }, para('')] });
    expect(() => applyElementStyle(odd, pickElementStyle(fancy()))).not.toThrow();
    const emptyTable = { ...(table as TableElement), rows: [] };
    expect(applyElementStyle(emptyTable, pickElementStyle(table))).toMatchObject({ rows: [] });
  });
});
