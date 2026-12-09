import { describe, expect, it } from 'vitest';
import { isSpeakingCell, scrollToReveal, type ScrollView } from './sheet-speech-highlight';

const HEADER = { headerW: 46, headerH: 24 };
const VIEW: ScrollView = { left: 0, top: 0, width: 400, height: 300 };

describe('isSpeakingCell (the highlight index math)', () => {
  const target = { sheetIndex: 1, row: 4, col: 1, endCol: 3 };
  it('marks exactly the cells of the row block on the reading sheet', () => {
    const hits: Array<[number, number]> = [];
    for (let r = 0; r < 8; r += 1) for (let c = 0; c < 6; c += 1) if (isSpeakingCell(target, 1, r, c)) hits.push([r, c]);
    expect(hits).toEqual([[4, 1], [4, 2], [4, 3]]);
  });
  it('marks nothing on another sheet, or without a target', () => {
    expect(isSpeakingCell(target, 0, 4, 2)).toBe(false);
    expect(isSpeakingCell(null, 0, 0, 0)).toBe(false);
    expect(isSpeakingCell(undefined, 0, 0, 0)).toBe(false);
  });
  it('a single-column unit marks one cell', () => {
    expect(isSpeakingCell({ sheetIndex: 0, row: 0, col: 2, endCol: 2 }, 0, 0, 2)).toBe(true);
    expect(isSpeakingCell({ sheetIndex: 0, row: 0, col: 2, endCol: 2 }, 0, 0, 3)).toBe(false);
  });
});

describe('scrollToReveal', () => {
  it('leaves the scroll alone when the cell is already fully visible', () => {
    expect(scrollToReveal({ x: 100, y: 100, w: 80, h: 22 }, VIEW, HEADER)).toEqual({ left: 0, top: 0 });
    const scrolled: ScrollView = { left: 200, top: 500, width: 400, height: 300 };
    expect(scrollToReveal({ x: 300, y: 600, w: 80, h: 22 }, scrolled, HEADER)).toEqual({ left: 200, top: 500 });
  });

  it('scrolls down just enough to show a row below the viewport (with the grid padding)', () => {
    expect(scrollToReveal({ x: 100, y: 900, w: 80, h: 22 }, VIEW, HEADER)).toEqual({ left: 0, top: 900 + 22 - 300 + 16 });
  });

  it('scrolls up to a row above the viewport, leaving room for the column header strip', () => {
    const scrolled: ScrollView = { left: 0, top: 800, width: 400, height: 300 };
    expect(scrollToReveal({ x: 100, y: 200, w: 80, h: 22 }, scrolled, HEADER)).toEqual({ left: 0, top: 200 - 24 });
  });

  it('scrolls right and left the same way', () => {
    expect(scrollToReveal({ x: 700, y: 100, w: 80, h: 22 }, VIEW, HEADER).left).toBe(700 + 80 - 400 + 16);
    const scrolled: ScrollView = { left: 900, top: 0, width: 400, height: 300 };
    expect(scrollToReveal({ x: 200, y: 100, w: 80, h: 22 }, scrolled, HEADER).left).toBe(200 - 46);
  });

  it('never scrolls to a negative offset', () => {
    const scrolled: ScrollView = { left: 30, top: 30, width: 400, height: 300 };
    expect(scrollToReveal({ x: 10, y: 10, w: 40, h: 20 }, scrolled, HEADER)).toEqual({ left: 0, top: 0 });
  });

  it('a frozen row never scrolls vertically (it is always on screen), horizontal still follows', () => {
    const scrolled: ScrollView = { left: 0, top: 800, width: 400, height: 300 };
    expect(scrollToReveal({ x: 700, y: 24, w: 80, h: 22 }, scrolled, { ...HEADER, frozenRow: true })).toEqual({ left: 700 + 80 - 400 + 16, top: 800 });
  });

  it('a pad of 0 puts the far edge flush with the viewport', () => {
    expect(scrollToReveal({ x: 100, y: 900, w: 80, h: 20 }, VIEW, { ...HEADER, pad: 0 }).top).toBe(900 + 20 - 300);
  });
});
