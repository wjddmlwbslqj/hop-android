/**
 * Where a dropdown / popover goes relative to its anchor (pure; the DOM lives in `ui/slide-popover.ts`).
 *
 * The popover opens below the anchor when there is room (or more room than above), otherwise above; it is clamped
 * into the viewport horizontally and its max height shrinks to the room that is left, so it never leaves the screen
 * (phones, the soft keyboard shrinking the visual viewport, a ribbon scrolled to the edge).
 */
export interface Box {
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface PopoverWant {
  width: number;
  maxHeight: number;
  /** below this much room the popover prefers the other side (default 180) */
  minHeight?: number;
}

export interface PopoverPlacement {
  left: number;
  width: number;
  maxHeight: number;
  placement: 'below' | 'above';
  /** y (client coordinates) of the edge that touches the anchor: the popover's top when below, its bottom when above */
  edge: number;
}

const finite = (n: number, fallback: number) => (Number.isFinite(n) ? n : fallback);

/** `viewport` is the visual viewport box (left/top are its offsets). */
export function placePopover(
  anchor: Box,
  viewport: Box,
  want: PopoverWant,
  opts: { gap?: number; margin?: number } = {},
): PopoverPlacement {
  const gap = opts.gap ?? 4;
  const margin = opts.margin ?? 8;
  const vw = Math.max(1, finite(viewport.width, 320));
  const vh = Math.max(1, finite(viewport.height, 480));
  const vl = finite(viewport.left, 0);
  const vt = finite(viewport.top, 0);

  const width = Math.max(120, Math.min(want.width, vw - margin * 2));
  const maxLeft = vl + vw - margin - width;
  const left = Math.round(Math.max(vl + margin, Math.min(finite(anchor.left, vl + margin), maxLeft)));

  const anchorTop = finite(anchor.top, vt);
  const anchorBottom = anchorTop + finite(anchor.height, 0);
  const below = vt + vh - anchorBottom - gap - margin;
  const above = anchorTop - vt - gap - margin;
  const wanted = Math.min(want.maxHeight, want.minHeight ?? 180);
  const placeBelow = below >= wanted || below >= above;
  const room = Math.max(80, placeBelow ? below : above);
  const maxHeight = Math.round(Math.min(want.maxHeight, room));

  return placeBelow
    ? { left, width, maxHeight, placement: 'below', edge: Math.round(anchorBottom + gap) }
    : { left, width, maxHeight, placement: 'above', edge: Math.round(anchorTop - gap) };
}
