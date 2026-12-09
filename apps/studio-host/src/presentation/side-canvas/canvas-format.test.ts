import { describe, expect, it } from 'vitest';
import {
  changeFontSize,
  isTextual,
  isUsableColor,
  MAX_FONT_SIZE,
  MAX_STROKE_WIDTH,
  MIN_FONT_SIZE,
  readTextStyle,
  setFill,
  setOpacity,
  setOutline,
  setStrokeWidth,
  setTextColor,
  toggleBold,
} from './canvas-format';
import { newShape, newTextBox } from './canvas-elements';

const size = { w: 640, h: 360 };

describe('canvas format', () => {
  it('accepts only whitelisted colors', () => {
    expect(isUsableColor('#fff')).toBe(true);
    expect(isUsableColor('none')).toBe(true);
    expect(isUsableColor('url(javascript:alert(1))')).toBe(false);
    expect(isUsableColor('red;background:url(x)')).toBe(false);
    expect(isUsableColor(12)).toBe(false);
  });

  it('sets fill on shapes and text boxes, rejects bad colors and no-ops', () => {
    const shape = newShape('rect', size);
    expect(setFill(shape, '#ff0000')).toBe(true);
    expect(shape.fill).toBe('#ff0000');
    expect(setFill(shape, '#ff0000')).toBe(false);
    expect(setFill(shape, 'url(#x)')).toBe(false);
    shape.fillGradient = { from: '#000000', to: '#ffffff', angleDeg: 0 };
    expect(setFill(shape, '#ff0000')).toBe(true);
    expect(shape.fillGradient).toBeUndefined();
    const text = newTextBox(size, 'a');
    expect(setFill(text, '#ffeeaa')).toBe(true);
    expect(text.fill).toBe('#ffeeaa');
    expect(setFill(text, 'none')).toBe(true);
    expect(text.fill).toBeUndefined();
    expect(setFill(text, 'none')).toBe(false);
  });

  it('handles outlines and stroke width', () => {
    const shape = newShape('rect', size);
    expect(setOutline(shape, '#00ff00')).toBe(true);
    expect(setStrokeWidth(shape, 100)).toBe(true);
    expect(shape.strokeWidth).toBe(MAX_STROKE_WIDTH);
    expect(setStrokeWidth(shape, Number.NaN)).toBe(false);
    expect(setStrokeWidth(shape, MAX_STROKE_WIDTH)).toBe(false);
    shape.strokeWidth = 0;
    expect(setOutline(shape, '#112233')).toBe(true);
    expect(shape.strokeWidth).toBe(1.5);
    const text = newTextBox(size, 'a');
    expect(setOutline(text, '#112233')).toBe(true);
    expect(text.strokeWidth).toBe(1.5);
    expect(setOutline(text, 'none')).toBe(true);
    expect(text.stroke).toBeUndefined();
  });

  it('changes font size within limits', () => {
    const text = newTextBox(size, 'a');
    expect(changeFontSize(text, 2)).toBe(true);
    expect(readTextStyle(text)?.fontSize).toBe(20);
    for (let i = 0; i < 200; i += 1) changeFontSize(text, 10);
    expect(readTextStyle(text)?.fontSize).toBe(MAX_FONT_SIZE);
    expect(changeFontSize(text, 10)).toBe(false);
    for (let i = 0; i < 200; i += 1) changeFontSize(text, -10);
    expect(readTextStyle(text)?.fontSize).toBe(MIN_FONT_SIZE);
    expect(changeFontSize(text, 0)).toBe(false);
    expect(changeFontSize(text, Number.NaN)).toBe(false);
  });

  it('toggles bold on all runs and handles text color', () => {
    const text = newTextBox(size, 'a');
    expect(toggleBold(text)).toBe(true);
    expect(readTextStyle(text)?.bold).toBe(true);
    expect(toggleBold(text)).toBe(true);
    expect(readTextStyle(text)?.bold).toBe(false);
    expect(setTextColor(text, '#123456')).toBe(true);
    expect(setTextColor(text, '#123456')).toBe(false);
    expect(setTextColor(text, 'expression(1)')).toBe(false);
    expect(readTextStyle(text)?.color).toBe('#123456');
  });

  it('is empty-safe', () => {
    const text = newTextBox(size, '');
    text.paragraphs = [];
    expect(toggleBold(text)).toBe(false);
    expect(changeFontSize(text, 2)).toBe(false);
    expect(readTextStyle(text)?.fontSize).toBe(18);
    expect(readTextStyle(null)).toBeNull();
    expect(isTextual(null)).toBe(false);
  });

  it('clamps opacity', () => {
    const shape = newShape('rect', size);
    expect(setOpacity(shape, 0)).toBe(true);
    expect(shape.opacity).toBe(0.1);
    expect(setOpacity(shape, 0)).toBe(false);
    expect(setOpacity(shape, 7)).toBe(true);
    expect(shape.opacity).toBe(1);
    expect(setOpacity(shape, Number.NaN)).toBe(false);
  });
});
