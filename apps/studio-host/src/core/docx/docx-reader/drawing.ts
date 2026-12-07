import type { AnchorRelation, CharFormat, ImageAnchor, ImageWrap, Inline } from '../model';
import { attr, childElements, childPath, findDescendant, findDescendants, firstChild, textContent, type XmlElement } from '../xml';
import { emuToHwp, universalMeasureToHwp } from '../units';
import { MAX_NESTING, type BlockScope, type ReaderContext } from './context';
import { numberAttr } from './ooxml-values';

const RELATIONS: Record<string, AnchorRelation> = {
  page: 'paper', leftMargin: 'paper', rightMargin: 'paper', topMargin: 'paper', bottomMargin: 'paper',
  insideMargin: 'paper', outsideMargin: 'paper', margin: 'page', column: 'column',
  character: 'paragraph', paragraph: 'paragraph', line: 'paragraph',
};

/** `w:drawing` -> image inlines. Text boxes are flattened into trailing paragraphs. */
export function readDrawing(drawing: XmlElement, char: CharFormat, ctx: ReaderContext, scope: BlockScope): Inline[] {
  const inlines: Inline[] = [];
  for (const frame of childElements(drawing)) {
    if (frame.name === 'wp:inline') inlines.push(...readFrame(frame, null, char, ctx, scope));
    else if (frame.name === 'wp:anchor') inlines.push(...readFrame(frame, readAnchor(frame), char, ctx, scope));
  }
  return inlines;
}

function readFrame(
  frame: XmlElement, anchor: ImageAnchor | null, char: CharFormat, ctx: ReaderContext, scope: BlockScope,
): Inline[] {
  const extent = firstChild(frame, 'wp:extent');
  const width = emuToHwp(numberAttr(extent, 'cx') ?? 0);
  const height = emuToHwp(numberAttr(extent, 'cy') ?? 0);
  const graphicData = childPath(frame, 'a:graphic', 'a:graphicData');
  if (!graphicData) return [];
  const pic = firstChild(graphicData, 'pic:pic');
  if (pic) {
    const blip = findDescendant(pic, 'a:blip');
    const asset = ctx.images.fromRelationship(scope.partPath, attr(blip, 'r:embed'));
    if (!asset || width <= 0 || height <= 0) return [];
    return [{ kind: 'image', imageId: asset.id, width, height, anchor, char }];
  }
  flattenTextBoxes(graphicData, ctx, scope);
  const uri = attr(graphicData, 'uri') ?? '';
  if (uri.includes('chart')) ctx.warnings.add('docx:charts-dropped');
  else if (!findDescendant(graphicData, 'w:txbxContent')) ctx.warnings.add('docx:shapes-dropped');
  return [];
}

function readAnchor(anchor: XmlElement): ImageAnchor {
  const posH = firstChild(anchor, 'wp:positionH');
  const posV = firstChild(anchor, 'wp:positionV');
  return {
    horzRelTo: RELATIONS[attr(posH, 'relativeFrom') ?? ''] ?? 'column',
    vertRelTo: RELATIONS[attr(posV, 'relativeFrom') ?? ''] ?? 'paragraph',
    horzAlign: horizontalAlign(firstChild(posH, 'wp:align')),
    vertAlign: verticalAlign(firstChild(posV, 'wp:align')),
    horzOffset: offsetOf(posH),
    vertOffset: offsetOf(posV),
    wrap: wrapOf(anchor),
  };
}

function offsetOf(position: XmlElement | null): number {
  const offset = firstChild(position, 'wp:posOffset');
  const value = offset ? Number.parseFloat(textContent(offset)) : 0;
  return Number.isFinite(value) ? emuToHwp(value) : 0;
}

function horizontalAlign(align: XmlElement | null): ImageAnchor['horzAlign'] {
  const value = align ? textContent(align).trim() : '';
  if (value === 'center') return 'center';
  if (value === 'right' || value === 'outside') return 'right';
  if (value === 'left' || value === 'inside') return 'left';
  return null;
}

function verticalAlign(align: XmlElement | null): ImageAnchor['vertAlign'] {
  const value = align ? textContent(align).trim() : '';
  if (value === 'center') return 'center';
  if (value === 'bottom' || value === 'outside') return 'bottom';
  if (value === 'top' || value === 'inside') return 'top';
  return null;
}

function wrapOf(anchor: XmlElement): ImageWrap {
  if (firstChild(anchor, 'wp:wrapTopAndBottom')) return 'topAndBottom';
  if (firstChild(anchor, 'wp:wrapTight') || firstChild(anchor, 'wp:wrapThrough')) return 'tight';
  if (firstChild(anchor, 'wp:wrapNone')) return attr(anchor, 'behindDoc') === '1' ? 'behindText' : 'inFrontOfText';
  return 'square';
}

/** Legacy VML pictures (`w:pict`, `w:object`): inline image from `v:imagedata`. */
export function readVmlPicture(container: XmlElement, char: CharFormat, ctx: ReaderContext, scope: BlockScope): Inline[] {
  flattenTextBoxes(container, ctx, scope);
  const imageData = findDescendant(container, 'v:imagedata');
  if (!imageData) {
    if (!findDescendant(container, 'w:txbxContent')) ctx.warnings.add('docx:shapes-dropped');
    return [];
  }
  const shape = findDescendant(container, 'v:shape') ?? findDescendant(container, 'v:rect');
  const style = parseVmlStyle(attr(shape, 'style') ?? '');
  const width = universalMeasureToHwp(style.get('width')) ?? 0;
  const height = universalMeasureToHwp(style.get('height')) ?? 0;
  const asset = ctx.images.fromRelationship(scope.partPath, attr(imageData, 'r:id'));
  if (!asset || width <= 0 || height <= 0) return [];
  return [{ kind: 'image', imageId: asset.id, width, height, anchor: null, char }];
}

function parseVmlStyle(style: string): Map<string, string> {
  const entries = new Map<string, string>();
  for (const declaration of style.split(';')) {
    const colon = declaration.indexOf(':');
    if (colon > 0) entries.set(declaration.slice(0, colon).trim().toLowerCase(), declaration.slice(colon + 1).trim());
  }
  return entries;
}

function flattenTextBoxes(container: XmlElement, ctx: ReaderContext, scope: BlockScope): void {
  const boxes = findDescendants(container, 'w:txbxContent');
  if (boxes.length === 0) return;
  ctx.warnings.add('docx:text-boxes-flattened');
  if (scope.depth >= MAX_NESTING) {
    ctx.warnings.add('docx:nesting-too-deep');
    return;
  }
  for (const box of boxes) {
    const inner: BlockScope = { ...scope, table: null, depth: scope.depth + 1, trailing: [] };
    scope.trailing.push(...ctx.readBlocks(box, inner));
  }
}
