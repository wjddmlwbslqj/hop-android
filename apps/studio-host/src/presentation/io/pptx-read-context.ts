/**
 * Shared state of the PPTX reader (pure): what a slide is read with, the import report, and the box / placeholder
 * geometry helpers every element reader needs.
 */
import { attr, childElements, firstChild, type XmlElement } from '../../core/docx/xml';
import { emuToPt } from '../model/slide-model';
import type { SlideTheme } from '../model/themes';
import type { SchemeColors } from './pptx-read-color';

/** What the import could not keep one-to-one. All counts; the UI turns them into ONE notice (`pptx-import-notice.ts`). */
export interface PptxImportReport {
  /** Charts shown as the closest kind HOP can draw (radar, scatter, bubble, stock, surface, combo and stacked charts). */
  approximatedCharts: number;
  /** Shapes whose geometry HOP has no preset for (freeforms, flow-chart shapes, ...), shown as rectangles. */
  approximatedShapes: number;
  /** Objects with no counterpart in a slide (SmartArt, OLE objects, ink, media, charts without data), left out. */
  skippedObjects: number;
  /** Pictures kept in the file whose format the browser can not draw (EMF, WMF, TIFF). */
  unrenderableImages: number;
  /** Tables whose merged cells became separate cells. */
  mergedTables: number;
}

export function emptyImportReport(): PptxImportReport {
  return { approximatedCharts: 0, approximatedShapes: 0, skippedObjects: 0, unrenderableImages: 0, mergedTables: 0 };
}

export function hasImportWarnings(report: PptxImportReport): boolean {
  return Object.values(report).some((count) => count > 0);
}

/** A group's coordinate system: child offset / scale into slide points. */
export interface BoxTransform {
  ox: number;
  oy: number;
  sx: number;
  sy: number;
}

export const IDENTITY_TRANSFORM: BoxTransform = { ox: 0, oy: 0, sx: 1, sy: 1 };

export interface ElementBox {
  x: number;
  y: number;
  w: number;
  h: number;
  rotation: number;
}

/** Looks up the `a:xfrm` a placeholder inherits from its slide layout / master. */
export type PlaceholderXfrm = (placeholder: XmlElement | null | undefined) => XmlElement | null;

/** Formatting a paragraph or run takes from the layout / master when the slide does not set it. */
export interface InheritedText {
  fontSize?: number;
  bold?: boolean;
  color?: string;
  align?: 'left' | 'center' | 'right';
}

/** The inherited text formatting of a placeholder at an outline level (0 = top). Absent entries are not inherited. */
export type PlaceholderText = (placeholder: XmlElement | null | undefined, level: number) => InheritedText;

export interface ReadContext {
  entries: Map<string, Uint8Array>;
  /** Relationship id -> part path of the slide being read. */
  rels: Map<string, string>;
  scheme: SchemeColors;
  theme: SlideTheme;
  placeholderXfrm: PlaceholderXfrm;
  placeholderText: PlaceholderText;
  report: PptxImportReport;
}

const round2 = (value: number): number => Math.round(value * 100) / 100;
const emuAttr = (node: XmlElement | null | undefined, name: string, fallback: number): number => {
  const n = Number.parseFloat(attr(node, name) ?? '');
  return Number.isFinite(n) ? n : fallback;
};

/** Smallest box side kept (pt): lines have a zero side, but nothing is dropped. */
const MIN_SIDE_PT = 1;

export function readBox(xfrm: XmlElement | null | undefined, tf: BoxTransform = IDENTITY_TRANSFORM): ElementBox {
  const off = firstChild(xfrm, 'off');
  const ext = firstChild(xfrm, 'ext');
  return {
    x: round2(tf.ox + emuToPt(emuAttr(off, 'x', 0)) * tf.sx),
    y: round2(tf.oy + emuToPt(emuAttr(off, 'y', 0)) * tf.sy),
    w: round2(Math.max(MIN_SIDE_PT, emuToPt(emuAttr(ext, 'cx', 914400)) * tf.sx)),
    h: round2(Math.max(MIN_SIDE_PT, emuToPt(emuAttr(ext, 'cy', 457200)) * tf.sy)),
    rotation: round2(emuAttr(xfrm, 'rot', 0) / 60000),
  };
}

/** The transform of a `p:grpSp` nested in `parent`. */
export function groupTransform(group: XmlElement, parent: BoxTransform): BoxTransform {
  const xfrm = firstChild(firstChild(group, 'grpSpPr'), 'xfrm');
  const box = readBox(xfrm, parent);
  const chOff = firstChild(xfrm, 'chOff');
  const chExt = firstChild(xfrm, 'chExt');
  const cw = emuToPt(emuAttr(chExt, 'cx', 0)) || box.w;
  const ch = emuToPt(emuAttr(chExt, 'cy', 0)) || box.h;
  const sx = box.w / cw;
  const sy = box.h / ch;
  return {
    ox: box.x - emuToPt(emuAttr(chOff, 'x', 0)) * sx,
    oy: box.y - emuToPt(emuAttr(chOff, 'y', 0)) * sy,
    sx,
    sy,
  };
}

interface PlaceholderEntry {
  type: string;
  idx: string | undefined;
  sp: XmlElement;
}

function placeholdersOf(tree: XmlElement | null | undefined): PlaceholderEntry[] {
  const found: PlaceholderEntry[] = [];
  for (const sp of childElements(tree, 'sp')) {
    const ph = firstChild(firstChild(firstChild(sp, 'nvSpPr'), 'nvPr'), 'ph');
    if (ph) found.push({ type: attr(ph, 'type') ?? 'obj', idx: attr(ph, 'idx'), sp });
  }
  return found;
}

/** Placeholder types that share a master placeholder (a subtitle sits where the master's body sits). */
export function placeholderKind(type: string): 'title' | 'body' | 'dt' | 'ftr' | 'sldNum' {
  if (type === 'title' || type === 'ctrTitle') return 'title';
  if (type === 'dt' || type === 'ftr' || type === 'sldNum') return type;
  return 'body';
}

/** The shape of each tree (layout first, then master) that a slide placeholder inherits from, nearest first. */
export type PlaceholderSources = (placeholder: XmlElement | null | undefined) => XmlElement[];

/** `trees` are the `p:spTree` of the layout and then the master. */
export function placeholderSources(trees: ReadonlyArray<XmlElement | null | undefined>): PlaceholderSources {
  const lists = trees.map(placeholdersOf);
  return (ph) => {
    if (!ph) return [];
    const type = attr(ph, 'type') ?? 'obj';
    const idx = attr(ph, 'idx');
    const found: XmlElement[] = [];
    for (const list of lists) {
      const byIdx = idx === undefined ? undefined : list.find((entry) => entry.idx === idx);
      const match = byIdx ?? list.find((entry) => placeholderKind(entry.type) === placeholderKind(type) && (entry.idx === undefined || idx === undefined || entry.type === type));
      if (match) found.push(match.sp);
    }
    return found;
  };
}

/** `a:xfrm` of the first inherited placeholder shape that has a position. */
export function placeholderLookup(sources: PlaceholderSources): PlaceholderXfrm {
  return (ph) => {
    for (const sp of sources(ph)) {
      const xfrm = firstChild(firstChild(sp, 'spPr'), 'xfrm');
      if (xfrm) return xfrm;
    }
    return null;
  };
}
