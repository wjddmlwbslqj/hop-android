import type { AnchorRelation, ImageAnchor, ImageInline } from '../model';
import { el, type XmlElement } from '../xml';
import { hwpToEmu } from '../units';
import type { BlockScope, DocxWriterContext } from './context';
import { PICTURE_URI, REL_TYPES } from './namespaces';

const HORZ_RELATIONS: Record<AnchorRelation, string> = { paper: 'page', page: 'margin', column: 'column', paragraph: 'column' };
const VERT_RELATIONS: Record<AnchorRelation, string> = { paper: 'page', page: 'margin', column: 'margin', paragraph: 'paragraph' };
/** Word stacks anchored drawings by this value; any distinct positive number works. */
const BASE_RELATIVE_HEIGHT = 251658240;
const NO_DISTANCE = { distT: 0, distB: 0, distL: 0, distR: 0 };

/** `w:drawing` for an image, or null (with a warning) when its media is missing. */
export function drawingElement(image: ImageInline, ctx: DocxWriterContext, scope: BlockScope): XmlElement | null {
  const media = ctx.media.get(image.imageId);
  if (!media) {
    ctx.warnings.add('docx:missing-image-skipped');
    return null;
  }
  const relId = scope.rels.add(REL_TYPES.image, media.path.replace(/^word\//, ''));
  const id = ctx.nextDrawingId();
  const cx = Math.max(1, hwpToEmu(image.width));
  const cy = Math.max(1, hwpToEmu(image.height));
  const frame = { id, name: `Picture ${id}`, relId, cx, cy };
  const content = image.anchor ? anchorElement(image.anchor, frame) : inlineElement(frame);
  return el('w:drawing', {}, [content]);
}

interface FrameSpec {
  id: number;
  name: string;
  relId: string;
  cx: number;
  cy: number;
}

function inlineElement(frame: FrameSpec): XmlElement {
  return el('wp:inline', NO_DISTANCE, [
    el('wp:extent', { cx: frame.cx, cy: frame.cy }),
    el('wp:effectExtent', { l: 0, t: 0, r: 0, b: 0 }),
    ...frameTail(frame),
  ]);
}

/** CT_Anchor: simplePos, positionH, positionV, extent, effectExtent, wrap, docPr, cNvGraphicFramePr, graphic. */
function anchorElement(anchor: ImageAnchor, frame: FrameSpec): XmlElement {
  return el('wp:anchor', {
    ...NO_DISTANCE,
    simplePos: 0,
    relativeHeight: BASE_RELATIVE_HEIGHT + frame.id,
    behindDoc: anchor.wrap === 'behindText' ? 1 : 0,
    locked: 0,
    layoutInCell: 1,
    allowOverlap: 1,
  }, [
    el('wp:simplePos', { x: 0, y: 0 }),
    positionElement('wp:positionH', HORZ_RELATIONS[anchor.horzRelTo], anchor.horzAlign, anchor.horzOffset),
    positionElement('wp:positionV', VERT_RELATIONS[anchor.vertRelTo], anchor.vertAlign, anchor.vertOffset),
    el('wp:extent', { cx: frame.cx, cy: frame.cy }),
    el('wp:effectExtent', { l: 0, t: 0, r: 0, b: 0 }),
    wrapElement(anchor),
    ...frameTail(frame),
  ]);
}

function positionElement(name: string, relativeFrom: string, align: string | null, offset: number): XmlElement {
  const child = align
    ? el('wp:align', {}, [align])
    : el('wp:posOffset', {}, [String(hwpToEmu(offset))]);
  return el(name, { relativeFrom }, [child]);
}

function wrapElement(anchor: ImageAnchor): XmlElement {
  switch (anchor.wrap) {
    case 'topAndBottom': return el('wp:wrapTopAndBottom');
    case 'behindText':
    case 'inFrontOfText': return el('wp:wrapNone');
    case 'tight': return el('wp:wrapTight', { wrapText: 'bothSides' }, [rectanglePolygon()]);
    default: return el('wp:wrapSquare', { wrapText: 'bothSides' });
  }
}

/** Wrap polygon covering the whole picture (coordinates are in 1/21600 of the extent). */
function rectanglePolygon(): XmlElement {
  const point = (name: string, x: number, y: number): XmlElement => el(name, { x, y });
  return el('wp:wrapPolygon', { edited: 0 }, [
    point('wp:start', 0, 0),
    point('wp:lineTo', 0, 21600),
    point('wp:lineTo', 21600, 21600),
    point('wp:lineTo', 21600, 0),
    point('wp:lineTo', 0, 0),
  ]);
}

/** docPr, cNvGraphicFramePr and the picture graphic shared by inline and anchored frames. */
function frameTail(frame: FrameSpec): XmlElement[] {
  return [
    el('wp:docPr', { id: frame.id, name: frame.name }),
    el('wp:cNvGraphicFramePr', {}, [el('a:graphicFrameLocks', { noChangeAspect: 1 })]),
    el('a:graphic', {}, [el('a:graphicData', { uri: PICTURE_URI }, [pictureElement(frame)])]),
  ];
}

function pictureElement(frame: FrameSpec): XmlElement {
  return el('pic:pic', {}, [
    el('pic:nvPicPr', {}, [el('pic:cNvPr', { id: 0, name: frame.name }), el('pic:cNvPicPr')]),
    el('pic:blipFill', {}, [el('a:blip', { 'r:embed': frame.relId }), el('a:stretch', {}, [el('a:fillRect')])]),
    el('pic:spPr', {}, [
      el('a:xfrm', {}, [el('a:off', { x: 0, y: 0 }), el('a:ext', { cx: frame.cx, cy: frame.cy })]),
      el('a:prstGeom', { prst: 'rect' }, [el('a:avLst')]),
    ]),
  ]);
}
