import type { AnchorRelation, CharFormat, ImageAnchor, ImageInline, ImageWrap } from '../model';
import { attr, findDescendant, firstChild, type XmlElement } from '../xml';
import type { HwpxReaderContext } from './context';
import { flagAttr, intAttr, signedAttr } from './values';

const HORZ_RELATIONS: Record<string, AnchorRelation> = { PAPER: 'paper', PAGE: 'page', COLUMN: 'column', PARA: 'paragraph' };
const VERT_RELATIONS: Record<string, AnchorRelation> = { PAPER: 'paper', PAGE: 'page', PARA: 'paragraph', LINE: 'paragraph' };
const WRAPS: Record<string, ImageWrap> = {
  SQUARE: 'square', TIGHT: 'tight', THROUGH: 'tight', TOP_AND_BOTTOM: 'topAndBottom',
  BEHIND_TEXT: 'behindText', IN_FRONT_OF_TEXT: 'inFrontOfText',
};

/** `hp:pic` -> image inline (inline when placed like a character, otherwise anchored). */
export function readPicture(pic: XmlElement, char: CharFormat, ctx: HwpxReaderContext): ImageInline | null {
  const asset = ctx.images.get(attr(findDescendant(pic, 'hc:img'), 'binaryItemIDRef'));
  if (!asset) return null;
  const { width, height } = pictureSize(pic);
  if (width <= 0 || height <= 0) return null;
  const pos = firstChild(pic, 'hp:pos');
  const anchor = flagAttr(pos, 'treatAsChar') ? null : readAnchor(pos, attr(pic, 'textWrap'));
  return { kind: 'image', imageId: asset.id, width, height, anchor, char };
}

/** Displayed size: `hp:curSz`, falling back to the object size `hp:sz`. */
function pictureSize(pic: XmlElement): { width: number; height: number } {
  const current = firstChild(pic, 'hp:curSz');
  const object = firstChild(pic, 'hp:sz');
  const width = intAttr(current, 'width') || intAttr(object, 'width');
  const height = intAttr(current, 'height') || intAttr(object, 'height');
  return { width, height };
}

/**
 * HWPX offsets are measured from the aligned edge; only LEFT/TOP offsets map to
 * Word's absolute offsets, CENTER/RIGHT/BOTTOM map to Word's relative alignment.
 */
function readAnchor(pos: XmlElement | null, textWrap: string | undefined): ImageAnchor {
  const horzAlign = attr(pos, 'horzAlign') ?? 'LEFT';
  const vertAlign = attr(pos, 'vertAlign') ?? 'TOP';
  return {
    horzRelTo: HORZ_RELATIONS[attr(pos, 'horzRelTo') ?? ''] ?? 'column',
    vertRelTo: VERT_RELATIONS[attr(pos, 'vertRelTo') ?? ''] ?? 'paragraph',
    horzAlign: horzAlign === 'CENTER' ? 'center' : horzAlign === 'RIGHT' || horzAlign === 'OUTSIDE' ? 'right' : null,
    vertAlign: vertAlign === 'CENTER' ? 'center' : vertAlign === 'BOTTOM' || vertAlign === 'OUTSIDE' ? 'bottom' : null,
    horzOffset: signedAttr(pos, 'horzOffset'),
    vertOffset: signedAttr(pos, 'vertOffset'),
    wrap: WRAPS[textWrap ?? ''] ?? 'square',
  };
}
