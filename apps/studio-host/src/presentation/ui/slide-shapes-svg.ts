/**
 * DOM + PNG entry points for slide shapes and charts. The geometry lives in slide-svg-markup.ts / charts/*
 * (pure string builders); this module only parses that markup for the live canvas and delegates rasterization to
 * slide-raster.ts, so what you see is what the PNG export, document insertion and handouts get.
 */
import type { ChartSpec } from '../../charts/chart-spec';
import { SVG_NS } from '../../charts/svg-util';
import type { ChartElement, PresentationDeck, ShapeElement, Slide, SlideElement } from '../model/slide-model';
import type { SlideThemeId } from '../model/themes';
import { renderChartSpecPng, renderElementsPng, renderSlidePng, type SlidePngResult } from './slide-raster';
import { buildChartElementSvgMarkup, buildShapeSvgMarkup } from './slide-svg-markup';

export type { SlidePngResult } from './slide-raster';

const MAX_CACHED_MARKUP = 300;
const parsedCache = new Map<string, SVGSVGElement>();
let xmlParser: DOMParser | null = null;

/** Parses SVG markup once per distinct string (LRU) and hands out clones, so re-rendering unchanged slides is cheap. */
function svgFromMarkup(markup: string): SVGSVGElement {
  const cached = parsedCache.get(markup);
  if (cached) {
    parsedCache.delete(markup);
    parsedCache.set(markup, cached);
    return cached.cloneNode(true) as SVGSVGElement;
  }
  xmlParser ??= new DOMParser();
  const doc = xmlParser.parseFromString(markup, 'image/svg+xml');
  const root = doc.documentElement;
  if (!root || root.localName !== 'svg' || doc.getElementsByTagName('parsererror').length > 0) {
    return document.createElementNS(SVG_NS, 'svg');
  }
  const node = document.importNode(root, true) as unknown as SVGSVGElement;
  parsedCache.set(markup, node);
  if (parsedCache.size > MAX_CACHED_MARKUP) parsedCache.delete(parsedCache.keys().next().value as string);
  return node.cloneNode(true) as SVGSVGElement;
}

export function renderShapeSvg(el: ShapeElement, uid: string): SVGSVGElement {
  return svgFromMarkup(buildShapeSvgMarkup(el, uid));
}

export function renderChartSvg(el: ChartElement): SVGSVGElement {
  return svgFromMarkup(buildChartElementSvgMarkup(el));
}

/** Slide -> PNG (scale 2 = 2x slide points). `dataUrl` is computed lazily on first access. */
export function renderSlideToPngBytes(deck: PresentationDeck, slide: Slide, scale = 2): Promise<SlidePngResult> {
  return renderSlidePng(deck, slide, scale);
}

/** Chart on its own, e.g. for insertion into a Hangul/Word document. */
export function renderChartSpecToPngBytes(
  spec: ChartSpec,
  options: { width: number; height: number; scale?: number; frame?: boolean },
): Promise<SlidePngResult> {
  return renderChartSpecPng(spec, options);
}

/** A free-standing set of elements on a width x height artboard (side diagram canvas). White unless `background` is null. */
export function renderSlideElementsToPngBytes(
  elements: SlideElement[],
  options: { width: number; height: number; scale?: number; background?: string | null; themeId?: SlideThemeId },
): Promise<SlidePngResult> {
  return renderElementsPng(elements, options);
}
