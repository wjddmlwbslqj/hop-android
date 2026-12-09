/**
 * HOP markers inside a PPTX (pure): the few things of the slide model that DrawingML has no place for are written as
 * OPC extension elements, so a HOP save -> reopen -> save cycle loses nothing while every other consumer (PowerPoint,
 * LibreOffice, python-pptx) simply ignores an `ext` with an unknown `uri`.
 *
 *   deck     `p:presentation/p:extLst/p:ext/hop:deck`      theme identity (also derived from the master colours)
 *   slide    `p:sld/p:extLst/p:ext/hop:slide`              layout kind, transition + duration, fallback colour
 *   element  `p:cNvPr/a:extLst/a:ext/hop:el`               animation effect, lock, opacity
 *
 * Values are enums and numbers only (never document text). The readers validate everything: a hand-edited marker can
 * not put anything but a known value into the model.
 */
import { attr, childElements, firstChild, type XmlElement } from '../../core/docx/xml';
import type { ElementAnimationEffect, Slide, SlideElement, SlideLayoutKind, SlideTransitionType } from '../model/slide-model';
import { SLIDE_THEMES, type SlideThemeId } from '../model/themes';

export const HOP_NS = 'urn:hop-office:slides:1';
const URI_DECK = '{7B5C0D2E-31A4-4F6B-9E1D-5A2C8B6F0D01}';
const URI_SLIDE = '{7B5C0D2E-31A4-4F6B-9E1D-5A2C8B6F0D02}';
const URI_ELEMENT = '{7B5C0D2E-31A4-4F6B-9E1D-5A2C8B6F0D03}';

const LAYOUTS: readonly SlideLayoutKind[] = ['title', 'title-content', 'section', 'two-column', 'blank'];
const TRANSITIONS: readonly SlideTransitionType[] = ['none', 'fade', 'push', 'wipe', 'zoom', 'morph'];
const ANIMATIONS: readonly ElementAnimationEffect[] = ['none', 'appear', 'fadeIn', 'flyIn', 'zoomIn'];

const MAX_TRANSITION_MS = 10_000;
const HEX_COLOR = /^#[0-9A-Fa-f]{6}$/;
const validHex = (value: string | undefined): string | undefined => (value !== undefined && HEX_COLOR.test(value) ? value.toUpperCase() : undefined);

const pick = <T extends string>(list: readonly T[], value: string | undefined): T | undefined =>
  list.find((item) => item === value);

function boundedNumber(raw: string | undefined, min: number, max: number): number | undefined {
  if (raw === undefined || raw.trim() === '') return undefined;
  const n = Number(raw);
  return Number.isFinite(n) ? Math.min(max, Math.max(min, n)) : undefined;
}

function markerExt(prefix: 'p' | 'a', uri: string, tag: string, attrs: string): string {
  const ext = `<${prefix}:ext uri="${uri}"><hop:${tag} xmlns:hop="${HOP_NS}"${attrs}/></${prefix}:ext>`;
  return `<${prefix}:extLst>${ext}</${prefix}:extLst>`;
}

export function deckMarkerXml(themeId: SlideThemeId): string {
  return markerExt('p', URI_DECK, 'deck', ` theme="${themeId}"`);
}

export function slideMarkerXml(slide: Slide): string {
  const ms = Number.isFinite(slide.transitionMs) ? Math.min(MAX_TRANSITION_MS, Math.max(0, Math.round(slide.transitionMs))) : 0;
  const parts = [
    ` layout="${pick(LAYOUTS, slide.layout) ?? 'title-content'}"`,
    ` transition="${pick(TRANSITIONS, slide.transition) ?? 'none'}"`,
    ` transitionMs="${ms}"`,
    // `bg` is the solid fallback of a gradient background (the file only carries the gradient)
    slide.bgGradient && HEX_COLOR.test(slide.bg ?? '') ? ` bg="${slide.bg!.toUpperCase()}"` : '',
  ];
  return markerExt('p', URI_SLIDE, 'slide', parts.join(''));
}

/** `<a:extLst>` for a `p:cNvPr`, or '' when the element has nothing the file format cannot carry. */
export function elementMarkerXml(el: SlideElement): string {
  const animation = pick(ANIMATIONS, el.animation);
  // a shape with a gradient keeps its solid `fill` too (the colour the shape returns to when the gradient is removed)
  const gradient = el.kind === 'shape' ? el.fillGradient : undefined;
  const fallbackFill = el.kind === 'shape' && gradient ? validHex(el.fill) : undefined;
  const parts = [
    animation && animation !== 'none' ? ` animation="${animation}"` : '',
    fallbackFill && fallbackFill !== validHex(gradient?.from) ? ` fill="${fallbackFill}"` : '',
    el.locked ? ' locked="1"' : '',
    Number.isFinite(el.opacity) && el.opacity < 1 ? ` opacity="${Math.round(Math.max(0, el.opacity) * 1000) / 1000}"` : '',
  ].join('');
  return parts === '' ? '' : markerExt('a', URI_ELEMENT, 'el', parts);
}

function markerOf(owner: XmlElement | null | undefined, uri: string, tag: string): XmlElement | null {
  for (const ext of childElements(firstChild(owner, 'extLst'), 'ext')) {
    if (ext.attrs.uri !== uri) continue;
    const marker = firstChild(ext, tag);
    if (marker) return marker;
  }
  return null;
}

export function readDeckMarker(presentation: XmlElement): { themeId?: SlideThemeId } {
  const theme = attr(markerOf(presentation, URI_DECK, 'deck'), 'theme');
  const themeId = SLIDE_THEMES.find((t) => t.id === theme)?.id;
  return themeId ? { themeId } : {};
}

export interface SlideMarker {
  layout?: SlideLayoutKind;
  transition?: SlideTransitionType;
  transitionMs?: number;
  bg?: string;
}

/** The HOP slide marker, or null for a slide HOP did not write (a foreign file). */
export function readSlideMarker(slideRoot: XmlElement): SlideMarker | null {
  const marker = markerOf(slideRoot, URI_SLIDE, 'slide');
  if (!marker) return null;
  const layout = pick(LAYOUTS, attr(marker, 'layout'));
  const transition = pick(TRANSITIONS, attr(marker, 'transition'));
  const transitionMs = boundedNumber(attr(marker, 'transitionMs'), 0, MAX_TRANSITION_MS);
  const bg = HEX_COLOR.test(attr(marker, 'bg') ?? '') ? attr(marker, 'bg')!.toUpperCase() : undefined;
  return {
    ...(layout ? { layout } : {}),
    ...(transition ? { transition } : {}),
    ...(transitionMs !== undefined ? { transitionMs: Math.round(transitionMs) } : {}),
    ...(bg ? { bg } : {}),
  };
}

export interface ElementMarker {
  /** Solid fill kept next to a gradient fill (shapes only). */
  fill?: string;
  animation?: ElementAnimationEffect;
  locked?: boolean;
  opacity?: number;
}

/** `cNvPr` is the `p:cNvPr` of an sp / cxnSp / pic / graphicFrame. */
export function readElementMarker(cNvPr: XmlElement | null | undefined): ElementMarker {
  const marker = markerOf(cNvPr, URI_ELEMENT, 'el');
  if (!marker) return {};
  const animation = pick(ANIMATIONS, attr(marker, 'animation'));
  const opacity = boundedNumber(attr(marker, 'opacity'), 0, 1);
  const fill = validHex(attr(marker, 'fill'));
  return {
    ...(fill ? { fill } : {}),
    ...(animation ? { animation } : {}),
    ...(attr(marker, 'locked') === '1' ? { locked: true } : {}),
    ...(opacity !== undefined ? { opacity } : {}),
  };
}

/** `el` with the animation / lock / exact opacity of its marker; `alpha` (from the colour) is used when the marker has no opacity. */
export function withElementMarker<T extends SlideElement>(el: T, cNvPr: XmlElement | null | undefined, alpha?: number): T {
  const marker = readElementMarker(cNvPr);
  const opacity = marker.opacity ?? alpha;
  return {
    ...el,
    ...(marker.animation ? { animation: marker.animation } : {}),
    ...(marker.locked ? { locked: true } : {}),
    ...(opacity !== undefined ? { opacity } : {}),
  };
}
