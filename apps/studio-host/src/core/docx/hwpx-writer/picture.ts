import type { AnchorRelation, ImageAnchor, ImageInline, ImageWrap } from '../model';
import { el, type XmlElement } from '../xml';
import type { PixelSize } from './image-info';

/** HWPUNIT per CSS pixel (7200 / 96). */
const HWPUNIT_PER_PIXEL = 75;

const WRAPS: Record<ImageWrap, string> = {
  square: 'SQUARE', tight: 'TIGHT', topAndBottom: 'TOP_AND_BOTTOM', behindText: 'BEHIND_TEXT', inFrontOfText: 'IN_FRONT_OF_TEXT',
};
const HORZ_RELATIONS: Record<AnchorRelation, string> = { paper: 'PAPER', page: 'PAGE', column: 'COLUMN', paragraph: 'PARA' };
const VERT_RELATIONS: Record<AnchorRelation, string> = { paper: 'PAPER', page: 'PAGE', column: 'PARA', paragraph: 'PARA' };

export interface PictureRef {
  binaryItemId: string;
  pixels: PixelSize | null;
}

const IDENTITY = { e1: 1, e2: 0, e3: 0, e4: 0, e5: 1, e6: 0 };

function positionAttrs(anchor: ImageAnchor | null): Record<string, string | number> {
  const base = { treatAsChar: 1, affectLSpacing: 0, flowWithText: 1, allowOverlap: 0, holdAnchorAndSO: 0 };
  if (!anchor) {
    return { ...base, vertRelTo: 'PARA', horzRelTo: 'PARA', vertAlign: 'TOP', horzAlign: 'LEFT', vertOffset: 0, horzOffset: 0 };
  }
  return {
    ...base,
    treatAsChar: 0,
    allowOverlap: anchor.wrap === 'behindText' || anchor.wrap === 'inFrontOfText' ? 1 : 0,
    vertRelTo: VERT_RELATIONS[anchor.vertRelTo],
    horzRelTo: HORZ_RELATIONS[anchor.horzRelTo],
    vertAlign: (anchor.vertAlign ?? 'top').toUpperCase(),
    horzAlign: (anchor.horzAlign ?? 'left').toUpperCase(),
    vertOffset: anchor.vertAlign ? 0 : anchor.vertOffset,
    horzOffset: anchor.horzAlign ? 0 : anchor.horzOffset,
  };
}

/** Builds `<hp:pic>` mirroring the engine's own picture serialization. */
export function buildPicture(image: ImageInline, ref: PictureRef, instanceId: number): XmlElement {
  const { width, height, anchor } = image;
  const dimWidth = (ref.pixels?.width ?? Math.round(width / HWPUNIT_PER_PIXEL)) * HWPUNIT_PER_PIXEL;
  const dimHeight = (ref.pixels?.height ?? Math.round(height / HWPUNIT_PER_PIXEL)) * HWPUNIT_PER_PIXEL;
  return el('hp:pic', {
    id: instanceId,
    zOrder: instanceId,
    numberingType: 'PICTURE',
    textWrap: anchor ? WRAPS[anchor.wrap] : 'TOP_AND_BOTTOM',
    textFlow: 'BOTH_SIDES',
    lock: 0,
    dropcapstyle: 'None',
    href: '',
    groupLevel: 0,
    instid: instanceId,
    reverse: 0,
  }, [
    el('hp:offset', { x: 0, y: 0 }),
    el('hp:orgSz', { width, height }),
    el('hp:curSz', { width, height }),
    el('hp:flip', { horizontal: 0, vertical: 0 }),
    el('hp:rotationInfo', { angle: 0, centerX: Math.round(width / 2), centerY: Math.round(height / 2), rotateimage: 1 }),
    el('hp:renderingInfo', {}, [el('hc:transMatrix', IDENTITY), el('hc:scaMatrix', IDENTITY), el('hc:rotMatrix', IDENTITY)]),
    el('hp:imgRect', {}, [
      el('hc:pt0', { x: 0, y: 0 }),
      el('hc:pt1', { x: width, y: 0 }),
      el('hc:pt2', { x: width, y: height }),
      el('hc:pt3', { x: 0, y: height }),
    ]),
    el('hp:imgClip', { left: 0, right: dimWidth, top: 0, bottom: dimHeight }),
    el('hp:inMargin', { left: 0, right: 0, top: 0, bottom: 0 }),
    el('hp:imgDim', { dimwidth: dimWidth, dimheight: dimHeight }),
    el('hc:img', { binaryItemIDRef: ref.binaryItemId, bright: 0, contrast: 0, effect: 'REAL_PIC', alpha: 0 }),
    el('hp:effects', {}, [], true),
    el('hp:sz', { width, widthRelTo: 'ABSOLUTE', height, heightRelTo: 'ABSOLUTE', protect: 0 }),
    el('hp:pos', positionAttrs(anchor)),
    el('hp:outMargin', { left: 0, right: 0, top: 0, bottom: 0 }),
  ]);
}
