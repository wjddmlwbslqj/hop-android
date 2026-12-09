import { describe, expect, it } from 'vitest';
import { chartEl, para, run, shapeEl, tableEl, textBox } from '../test-support/deck-fixtures';
import { createFormatPainter } from './format-painter';
import { createTextElement, type SlideElement, type TextElement } from './slide-model';

const styled = (id: string): TextElement => createTextElement({
  id, x: 10, y: 10, w: 200, h: 60, fill: '#FFF2CC', opacity: 0.8,
  paragraphs: [para([run('Source', { fontSize: 30, fontFamily: '나눔고딕', bold: true, italic: true, strikethrough: true, color: '#C00000' })], { align: 'center' })],
});
const plain = (id: string): SlideElement => textBox(id, ['target text']);

describe('createFormatPainter', () => {
  it('starts idle and applies nothing', () => {
    const p = createFormatPainter();
    expect(p.isArmed()).toBe(false);
    expect(p.style()).toBeNull();
    expect(p.apply(plain('t'))).toEqual({ status: 'idle' });
    expect(p.cancel()).toBe(false);
  });

  it('one shot: picks, applies once as a NEW element, then disarms; the source style is a deep copy', () => {
    const source = styled('s');
    const p = createFormatPainter();
    expect(p.pick(source)).toBe(true);
    expect(p.isArmed()).toBe(true);
    source.paragraphs[0].runs[0].fontSize = 99; // later edits of the source do not leak into the copy
    const target = plain('t');
    const result = p.apply(target);
    expect(result.status).toBe('applied');
    if (result.status !== 'applied') return;
    expect(result.next).not.toBe(target);
    const next = result.next as TextElement;
    expect(next.paragraphs[0].runs[0]).toMatchObject({ fontSize: 30, fontFamily: '나눔고딕', bold: true, italic: true, strikethrough: true, color: '#C00000' });
    expect(next.paragraphs[0].runs[0].text).toBe('target text');
    expect(next.fill).toBe('#FFF2CC');
    expect(next.opacity).toBe(0.8);
    expect(next.id).toBe('t');
    expect(next.x).toBe(target.x);
    expect(p.isArmed()).toBe(false);
  });

  it('sticky: stays armed for several applications until cancelled', () => {
    const p = createFormatPainter();
    p.pick(styled('s'), { sticky: true });
    expect(p.isSticky()).toBe(true);
    for (let i = 0; i < 3; i += 1) expect(p.apply(plain(`t${i}`)).status).toBe('applied');
    expect(p.applied()).toBe(3);
    expect(p.isArmed()).toBe(true);
    expect(p.cancel()).toBe(true);
    expect(p.apply(plain('x')).status).toBe('idle');
  });

  it('applying to an element that already looks the same changes nothing ("same") and still ends a one-shot', () => {
    const p = createFormatPainter();
    const src = styled('s');
    p.pick(src);
    expect(p.apply(src).status).toBe('same');
    expect(p.isArmed()).toBe(false);
  });

  it('cross-kind: text style onto a shape works, table style onto text is refused and stays armed', () => {
    const p = createFormatPainter();
    p.pick(styled('s'));
    const onShape = p.apply(shapeEl('sh', 'x'));
    expect(onShape.status).toBe('applied');

    const q = createFormatPainter();
    q.pick(tableEl('tb', [['a', 'b'], ['c', 'd']]));
    expect(q.apply(plain('t')).status).toBe('incompatible');
    expect(q.isArmed()).toBe(true);
    expect(q.apply(chartEl('c')).status).toBe('incompatible');
    expect(q.apply(tableEl('tb2', [['x', 'y'], ['z', 'w']])).status).not.toBe('incompatible');
  });

  it('locked targets are skipped and keep the painter armed', () => {
    const p = createFormatPainter();
    p.pick(styled('s'));
    const locked = { ...plain('l'), locked: true } as SlideElement;
    expect(p.apply(locked).status).toBe('locked');
    expect(p.isArmed()).toBe(true);
  });

  it('picking again replaces the copied style', () => {
    const p = createFormatPainter();
    p.pick(styled('s'));
    const other = createTextElement({ id: 'o', paragraphs: [para([run('x', { fontSize: 12, fontFamily: 'Arial' })])] });
    p.pick(other);
    const out = p.apply(plain('t'));
    expect(out.status).toBe('applied');
    if (out.status === 'applied') expect((out.next as TextElement).paragraphs[0].runs[0].fontFamily).toBe('Arial');
  });

  describe('toggle (ribbon button)', () => {
    it('first press arms, second press after the double-click window cancels', () => {
      const p = createFormatPainter(400);
      expect(p.toggle(styled('s'), 1000)).toBe('armed');
      expect(p.isArmed()).toBe(true);
      expect(p.isSticky()).toBe(false);
      expect(p.toggle(styled('s'), 2000)).toBe('idle');
      expect(p.isArmed()).toBe(false);
    });

    it('a quick second press makes it sticky; a third press cancels', () => {
      const p = createFormatPainter(400);
      p.toggle(styled('s'), 1000);
      expect(p.toggle(styled('s'), 1250)).toBe('sticky');
      expect(p.isSticky()).toBe(true);
      expect(p.toggle(styled('s'), 1300)).toBe('idle');
    });

    it('is refused without a source and while idle', () => {
      const p = createFormatPainter();
      expect(p.toggle(null)).toBe('refused');
      expect(p.isArmed()).toBe(false);
    });
  });

  it('never mutates the target and survives hostile elements', () => {
    const p = createFormatPainter();
    p.pick(styled('s'), { sticky: true });
    const target = textBox('t', ['한글 emoji 😀 text']);
    const before = JSON.stringify(target);
    p.apply(target);
    expect(JSON.stringify(target)).toBe(before);
    const empty = { ...textBox('e', ['']), paragraphs: [] } as SlideElement;
    expect(() => p.apply(empty)).not.toThrow();
    expect(() => p.apply({ ...(textBox('n', ['x']) as object), x: Number.NaN } as SlideElement)).not.toThrow();
  });
});
