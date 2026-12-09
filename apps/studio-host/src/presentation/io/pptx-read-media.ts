/**
 * Pictures (`p:pic`) for the PPTX reader (pure): media bytes -> data URL with the right MIME type, alt text, outline and
 * the translucency the writer puts on the blip (`a:alphaModFix`).
 */
import { attr, firstChild, type XmlElement } from '../../core/docx/xml';
import { createImageElement, type ImageElement } from '../model/slide-model';
import { MEDIA_CONTENT_TYPES, isBrowserRenderable, mimeForMediaPath, sniffImage } from './pptx-media';
import { readBox, type BoxTransform, type ReadContext } from './pptx-read-context';
import { readLine } from './pptx-read-fill';
import { withElementMarker } from './pptx-hop-ext';

/** MIME type of media bytes: the bytes decide (a mislabelled extension must not win), the extension covers the rest. */
function mimeOf(bytes: Uint8Array, path: string): string {
  const kind = sniffImage(bytes);
  if (kind === 'svg') return 'image/svg+xml';
  if (kind !== 'other') return MEDIA_CONTENT_TYPES[kind];
  return mimeForMediaPath(path) ?? 'image/png';
}

export function bytesToDataUrl(bytes: Uint8Array, mime: string): string {
  const parts: string[] = [];
  for (let i = 0; i < bytes.length; i += 0x8000) {
    parts.push(String.fromCharCode(...bytes.subarray(i, i + 0x8000)));
  }
  return `data:${mime};base64,${btoa(parts.join(''))}`;
}

function blipOpacity(blip: XmlElement | null): number | undefined {
  const amt = Number(attr(firstChild(blip, 'alphaModFix'), 'amt'));
  return Number.isFinite(amt) && amt >= 0 && amt < 100000 ? Math.round(amt) / 100000 : undefined;
}

/** A `p:pic` as an image element, or null when its picture part is missing (the caller counts it as skipped). */
export function readPicture(node: XmlElement, ctx: ReadContext, tf: BoxTransform, zIndex: number): ImageElement | null {
  const blip = firstChild(firstChild(node, 'blipFill'), 'blip');
  const embed = attr(blip, 'r:embed') ?? attr(blip, 'embed');
  const mediaPath = embed ? ctx.rels.get(embed) : undefined;
  const bytes = mediaPath ? ctx.entries.get(mediaPath) : undefined;
  if (!mediaPath || !bytes) return null;

  const cNvPr = firstChild(firstChild(node, 'nvPicPr'), 'cNvPr');
  const spPr = firstChild(node, 'spPr');
  const mime = mimeOf(bytes, mediaPath);
  if (!isBrowserRenderable(mime)) ctx.report.unrenderableImages += 1;
  const outline = readLine(firstChild(spPr, 'ln'), ctx.scheme);
  const name = attr(cNvPr, 'name');
  const alt = attr(cNvPr, 'descr');
  const image = createImageElement(bytesToDataUrl(bytes, mime), mime, {
    ...readBox(firstChild(spPr, 'xfrm'), tf),
    zIndex,
    ...(name ? { name } : {}),
    ...(alt ? { alt } : {}),
    ...(outline && outline.color !== 'none' && outline.color !== '' ? { stroke: outline.color, strokeWidth: outline.widthPt } : {}),
  });
  return withElementMarker(image, cNvPr, blipOpacity(blip));
}
