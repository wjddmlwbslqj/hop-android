/**
 * Index and scroll math of the read-aloud highlight (pure, so it is testable without a DOM).
 *
 * The grid is virtualized: only the cells near the viewport exist as elements, so the highlight is a predicate the
 * grid asks for every cell it paints (`isSpeakingCell`), and revealing the row is a scroll offset
 * (`scrollToReveal`) that never touches the selection (reading must not move the cursor the user may be working with).
 */
import type { SheetSpeechTarget } from './sheet-speech-session';

/** Does the cell (`row`, `col`) of the sheet at `sheetIndex` belong to what is being read? */
export function isSpeakingCell(
  target: Pick<SheetSpeechTarget, 'sheetIndex' | 'row' | 'col' | 'endCol'> | null | undefined,
  sheetIndex: number,
  row: number,
  col: number,
): boolean {
  return Boolean(target) && target!.sheetIndex === sheetIndex && target!.row === row && col >= target!.col && col <= target!.endCol;
}

/** A cell box in grid pixels (header strips included, like the grid's own `colLeft` / `rowTop`). */
export interface ScrollBox {
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface ScrollView {
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface ScrollRevealOptions {
  headerW: number;
  headerH: number;
  /** extra pixels left visible past the far edge (the grid's own value) */
  pad?: number;
  /** the row is frozen: it is always on screen, scrolling vertically would only throw the sheet back to the top */
  frozenRow?: boolean;
}

export interface ScrollPosition {
  left: number;
  top: number;
}

function reveal(start: number, size: number, scroll: number, viewport: number, header: number, pad: number): number {
  if (start < scroll + header) return Math.max(0, start - header);
  if (start + size > scroll + viewport) return start + size - viewport + pad;
  return scroll;
}

/** The scroll offsets that bring `box` fully into `view`; unchanged on an axis where it is already visible. */
export function scrollToReveal(box: ScrollBox, view: ScrollView, options: ScrollRevealOptions): ScrollPosition {
  const pad = options.pad ?? 16;
  return {
    left: reveal(box.x, box.w, view.left, view.width, options.headerW, pad),
    top: options.frozenRow ? view.top : reveal(box.y, box.h, view.top, view.height, options.headerH, pad),
  };
}
