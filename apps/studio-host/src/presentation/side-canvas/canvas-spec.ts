/**
 * Scratch deck <-> GraphicSpec (PURE). The spec is the D5 carrier payload; the deck is what the canvas edits.
 * `graphicSpecToDeck(deckToGraphicSpec(deck))` is stable: a second round trip yields an identical spec.
 */
import {
  encodeGraphicSpecResult,
  type EncodeFailure,
  type GraphicSpec,
} from '../../host/graphic-spec/graphic-spec-codec';
import type { PresentationDeck } from '../model/slide-model';
import { canvasBackgroundOf, canvasSizeOf, canvasSlide, createScratchDeck } from './canvas-deck';
import { clampCanvasSize, ratioIdForSize, ratioLabelFor } from './canvas-presets';
import { compactElements, reviveElements } from './canvas-revive';

export function deckToGraphicSpec(deck: PresentationDeck): GraphicSpec {
  const size = canvasSizeOf(deck);
  const background = canvasBackgroundOf(deck);
  const label = ratioLabelFor(ratioIdForSize(size));
  return {
    v: 1,
    kind: 'diagram',
    canvas: { w: size.w, h: size.h, ratio: label, ...(background === 'transparent' ? { bg: 'transparent' as const } : {}) },
    elements: compactElements(canvasSlide(deck).elements),
    createdBy: 'hop',
  };
}

/** A fresh scratch deck from a (validated) diagram spec; null for chart specs or specs without a usable canvas. */
export function graphicSpecToDeck(spec: GraphicSpec): PresentationDeck | null {
  if (spec.kind !== 'diagram') return null;
  const size = clampCanvasSize(spec.canvas);
  return createScratchDeck(size, {
    background: spec.canvas.bg === 'transparent' ? 'transparent' : 'white',
    elements: reviveElements(spec.elements),
  });
}

export type CarrierDecision =
  | { carrier: true; text: string }
  | { carrier: false; reason: EncodeFailure };

/** Whether the spec fits the carrier caps; `text` is the full description (summary line + marker) when it does. */
export function decideCarrier(spec: GraphicSpec, summary?: string): CarrierDecision {
  const result = encodeGraphicSpecResult(spec, summary);
  return result.ok ? { carrier: true, text: result.text } : { carrier: false, reason: result.reason };
}
