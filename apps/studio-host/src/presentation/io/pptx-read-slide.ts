/**
 * One slide of a PPTX -> `Slide` (pure): background (own, then layout, then master), layout kind, transition, notes.
 *
 * A slide HOP wrote carries a HOP marker with the exact values; a foreign slide derives them: the layout kind from the
 * slide layout's `type`, the transition from `p:transition`, the background from the inheritance chain, so a dark master
 * is not shown as a white slide with white text.
 */
import { attr, childElements, findDescendants, firstChild, parseXml, type XmlElement } from '../../core/docx/xml';
import { t } from '../../hop-i18n';
import { createId, type Slide, type SlideLayoutKind, type SlideTransitionType } from '../model/slide-model';
import { readSlideMarker, type SlideMarker } from './pptx-hop-ext';
import { decodeUtf8 } from './pptx-read-package';
import type { ReadContext } from './pptx-read-context';
import { readBackgroundFill, type ReadFill, type ThemeFillStyles } from './pptx-read-fill';
import { paragraphText } from './pptx-read-text';
import { readTree } from './pptx-read-tree';

/** The part of a slide's inheritance chain the background needs: `p:bg` of the layout, then the master. */
export interface SlideChain {
  /** `p:bg` elements nearest first (layout, master). */
  backgrounds: Array<XmlElement | null>;
  /** Fill styles of the master's theme (`p:bgRef` points into them). */
  fillStyles: ThemeFillStyles;
  layoutType: string | undefined;
}

const DEFAULT_TRANSITION_MS = 350;
const LAYOUT_TYPES: ReadonlyMap<string, SlideLayoutKind> = new Map([
  ['title', 'title'], ['titleOnly', 'title-content'], ['obj', 'title-content'], ['tx', 'title-content'], ['objTx', 'title-content'],
  ['secHead', 'section'], ['twoObj', 'two-column'], ['twoTxTwoObj', 'two-column'], ['twoColTx', 'two-column'],
  ['objOnly', 'blank'], ['blank', 'blank'],
]);

function layoutKindOf(layoutType: string | undefined): SlideLayoutKind {
  return (layoutType ? LAYOUT_TYPES.get(layoutType) : undefined) ?? 'title-content';
}

/** `p:transition`, also when PowerPoint wraps it in `mc:AlternateContent`. */
function findTransition(root: XmlElement): XmlElement | null {
  const direct = firstChild(root, 'transition');
  if (direct) return direct;
  for (const alt of childElements(root, 'AlternateContent')) {
    for (const branch of ['Choice', 'Fallback']) {
      const found = firstChild(firstChild(alt, branch), 'transition');
      if (found) return found;
    }
  }
  return null;
}

function transitionOf(root: XmlElement): SlideTransitionType {
  const node = findTransition(root);
  if (!node) return 'none';
  if (firstChild(node, 'push')) return 'push';
  if (firstChild(node, 'wipe')) return 'wipe';
  if (firstChild(node, 'zoom')) return 'zoom';
  return 'fade';
}

function ownOrInheritedFill(cSld: XmlElement | null, ctx: ReadContext, chain: SlideChain): { fill: ReadFill | undefined; inherited: boolean } {
  const own = readBackgroundFill(firstChild(cSld, 'bg'), ctx.scheme, chain.fillStyles);
  if (own) return { fill: own, inherited: false };
  for (const bg of chain.backgrounds) {
    const fill = readBackgroundFill(bg, ctx.scheme, chain.fillStyles);
    if (fill) return { fill, inherited: true };
  }
  return { fill: undefined, inherited: true };
}

interface Background {
  bg?: string;
  bgGradient?: NonNullable<Slide['bgGradient']>;
}

/**
 * The background to store in the slide. A background inherited from the layout / master that is the theme's own colour
 * is not stored (the slide follows the theme, exactly as before it was saved); anything else is, so the slide looks as
 * it did in the file.
 */
function backgroundOf(cSld: XmlElement | null, ctx: ReadContext, chain: SlideChain, marker: SlideMarker | null): Background {
  const { fill, inherited } = ownOrInheritedFill(cSld, ctx, chain);
  if (!fill || fill.kind === 'none') return {};
  if (fill.kind === 'solid') {
    return inherited && fill.color === ctx.theme.bg.toUpperCase() ? {} : { bg: fill.color };
  }
  // a gradient: the solid colour is the fallback of readers that can not draw one; the HOP marker keeps the saved one
  const fallback = marker ? marker.bg : fill.gradient.from;
  return { bgGradient: fill.gradient, ...(fallback ? { bg: fallback } : {}) };
}

function readNotes(entries: Map<string, Uint8Array>, notesPath: string | undefined): string {
  const bytes = notesPath ? entries.get(notesPath) : undefined;
  if (!bytes) return '';
  const root = parseXml(decodeUtf8(bytes));
  const bodies = findDescendants(root, 'sp').filter((sp) => {
    const ph = firstChild(firstChild(firstChild(sp, 'nvSpPr'), 'nvPr'), 'ph');
    return ph && (attr(ph, 'type') === 'body' || attr(ph, 'idx') === '1');
  });
  const paragraphs = (bodies.length > 0 ? bodies : [root]).flatMap((sp) => findDescendants(sp, 'p'));
  return paragraphs.map(paragraphText).join('\n').trim();
}

export interface SlideSource {
  root: XmlElement;
  notesPath: string | undefined;
  index: number;
}

export function readSlide(source: SlideSource, ctx: ReadContext, chain: SlideChain): Slide {
  const { root, index } = source;
  const cSld = firstChild(root, 'cSld');
  const marker = readSlideMarker(root);
  return {
    id: createId('sld'),
    title: attr(cSld, 'name') || t('hop.brandingLeaks.importedSlideTitle', { n: index + 1 }),
    layout: marker?.layout ?? layoutKindOf(chain.layoutType),
    ...backgroundOf(cSld, ctx, chain, marker),
    transition: marker?.transition ?? transitionOf(root),
    transitionMs: marker?.transitionMs ?? DEFAULT_TRANSITION_MS,
    notes: readNotes(ctx.entries, source.notesPath),
    elements: readTree(firstChild(cSld, 'spTree'), ctx),
  };
}
