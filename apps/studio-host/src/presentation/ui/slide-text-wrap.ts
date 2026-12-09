/**
 * Greedy line breaking for the slide text layout: glyph/atom model, CJK-aware atomization (Korean breaks between any two
 * characters, kinsoku for closing/opening punctuation) and the width cache. Pure; measurement is injected.
 */
import { isNoLineEnd, isNoLineStart, isWrapAnywhere } from './slide-text-chars';

export type MeasureFn = (text: string, font: string) => number;

export interface StyleRun {
  font: string;
  size: number;
  color: string;
  underline: boolean;
  strikethrough: boolean;
}

export interface Glyph {
  ch: string;
  style: StyleRun;
}

export interface Atom {
  glyphs: Glyph[];
  space: boolean;
  width: number;
}
export function toAtoms(glyphs: Glyph[]): Atom[] {
  const atoms: Atom[] = [];
  let holdNext = false; // previous atom was an opening bracket: glue the next glyph to it
  for (const glyph of glyphs) {
    const last = atoms[atoms.length - 1];
    if (glyph.ch === ' ') {
      atoms.push({ glyphs: [glyph], space: true, width: 0 });
      holdNext = false;
    } else if (last && !last.space && (holdNext || isNoLineStart(glyph.ch))) {
      last.glyphs.push(glyph);
      holdNext = isNoLineEnd(glyph.ch);
    } else if (last && !last.space && !isWrapAnywhere(glyph.ch) && !isWrapAnywhere(last.glyphs[last.glyphs.length - 1].ch)) {
      last.glyphs.push(glyph); // consecutive non-CJK glyphs form a word
      holdNext = false;
    } else {
      atoms.push({ glyphs: [glyph], space: false, width: 0 });
      holdNext = isNoLineEnd(glyph.ch);
    }
  }
  return atoms;
}

export class WidthCache {
  private readonly cache = new Map<string, number>();
  constructor(private readonly measure: MeasureFn) {}
  width(text: string, font: string): number {
    const key = `${font}|${text}`;
    let value = this.cache.get(key);
    if (value === undefined) {
      value = this.measure(text, font);
      this.cache.set(key, value);
    }
    return value;
  }
  glyphs(glyphs: Glyph[]): number {
    return segments(glyphs).reduce((sum, seg) => sum + this.width(seg.text, seg.style.font), 0);
  }
}

export function segments(glyphs: Glyph[]): Array<{ text: string; style: StyleRun }> {
  const out: Array<{ text: string; style: StyleRun }> = [];
  for (const g of glyphs) {
    const last = out[out.length - 1];
    if (last && last.style === g.style) last.text += g.ch;
    else out.push({ text: g.ch, style: g.style });
  }
  return out;
}

/** Greedy fill; returns the glyph list of every line (trailing spaces removed). */
export function wrapAtoms(atoms: Atom[], avail: number, cache: WidthCache): Glyph[][] {
  const limit = avail + 0.01;
  const lines: Glyph[][] = [];
  let line: Glyph[] = [];
  let lineW = 0;
  let pendingSpace: Glyph | null = null;
  const breakLine = () => {
    lines.push(line);
    line = [];
    lineW = 0;
  };
  // overflow-wrap: anywhere. A single word wider than the line is re-broken per character.
  const placePerGlyph = (glyphs: Glyph[]) => {
    for (const glyph of glyphs) {
      const gw = cache.glyphs([glyph]);
      if (line.length && lineW + gw > limit) breakLine();
      line.push(glyph);
      lineW += gw;
    }
  };
  for (const atom of atoms) {
    if (atom.space) {
      if (line.length) pendingSpace = atom.glyphs[0];
      continue;
    }
    const w = cache.glyphs(atom.glyphs);
    const spaceW = pendingSpace ? cache.glyphs([pendingSpace]) : 0;
    if (line.length && lineW + spaceW + w > limit) {
      breakLine(); // the pending space hangs at the wrap point and is dropped
    } else if (pendingSpace) {
      line.push(pendingSpace);
      lineW += spaceW;
    }
    pendingSpace = null;
    if (w <= limit) {
      line.push(...atom.glyphs);
      lineW += w;
    } else {
      placePerGlyph(atom.glyphs);
    }
  }
  if (line.length) lines.push(line);
  return lines;
}
