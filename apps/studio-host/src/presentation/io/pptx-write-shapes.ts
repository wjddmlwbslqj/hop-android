/**
 * Slide elements -> DrawingML shape XML (`p:sp`, `p:cxnSp`, `p:pic`, `p:graphicFrame`) for the PPTX writer (pure).
 * Everything the model keeps and DrawingML can hold is written in the form the reader reads back (anchor, gradient with
 * its CSS angle, shadow, alpha, picture alt text and outline); the rest (animation, lock, exact opacity) travels in the HOP
 * marker of `pptx-hop-ext.ts`.
 */
import { escapeXml } from '../../core/docx/xml';
import type { ImageElement, ShapeElement, ShapePreset, SlideElement, TextElement, VerticalAlign } from '../model/slide-model';
import { elementMarkerXml } from './pptx-hop-ext';
import { alphaOf, clamp, emu, finiteOr, gradientFillXml, lineXml, solidFillXml } from './pptx-write-fill';
import { serializeParagraphs } from './pptx-write-text';

const PRST_MAP: Readonly<Record<ShapePreset, string>> = {
  rect: 'rect',
  roundRect: 'roundRect',
  ellipse: 'ellipse',
  triangle: 'triangle',
  diamond: 'diamond',
  rightArrow: 'rightArrow',
  leftArrow: 'leftArrow',
  upArrow: 'upArrow',
  downArrow: 'downArrow',
  star5: 'star5',
  callout: 'wedgeRoundRectCallout',
  line: 'line',
  arrowLine: 'line',
};

const ANCHOR_MAP: Readonly<Record<VerticalAlign, string>> = { top: 't', middle: 'ctr', bottom: 'b' };
const SHADOW = '<a:effectLst><a:outerShdw blurRad="50800" dist="25400" dir="2700000"><a:srgbClr val="000000"><a:alpha val="25000"/></a:srgbClr></a:outerShdw></a:effectLst>';

/** `rot` of an `a:xfrm`: 0..21600000 (60000ths of a degree), negative angles wrap. */
export function rotationAttr(rotation: number | undefined): string {
  const deg = ((finiteOr(rotation, 0) % 360) + 360) % 360;
  return deg === 0 ? '' : ` rot="${Math.round(deg * 60000)}"`;
}

export function xfrmXml(el: SlideElement, tag: 'a:xfrm' | 'p:xfrm' = 'a:xfrm'): string {
  const rot = tag === 'a:xfrm' ? rotationAttr(el.rotation) : '';
  const cx = Math.max(12700, emu(el.w));
  const cy = Math.max(12700, emu(el.h));
  return `<${tag}${rot}><a:off x="${emu(el.x)}" y="${emu(el.y)}"/><a:ext cx="${cx}" cy="${cy}"/></${tag}>`;
}

/** `p:cNvPr` with the optional alt text and the HOP marker of the element. */
export function cNvPrXml(el: SlideElement, spId: number, descr?: string): string {
  const alt = descr ? ` descr="${escapeXml(descr)}"` : '';
  const marker = elementMarkerXml(el);
  const open = `<p:cNvPr id="${spId}" name="${escapeXml(el.name)}"${alt}`;
  return marker ? `${open}>${marker}</p:cNvPr>` : `${open}/>`;
}

export function serializeTextElement(el: TextElement, spId: number): string {
  const alpha = alphaOf(el.opacity);
  const fill = el.fill && el.fill !== 'none' ? solidFillXml(el.fill, 'FFFFFF', alpha) : '<a:noFill/>';
  const line = lineXml(el.stroke, el.strokeWidth ?? 0, 'CBD5E1', alpha);
  const anchor = ANCHOR_MAP[el.verticalAlign] ?? 't';
  const body = serializeParagraphs(el.paragraphs, { alpha });
  return (
    `<p:sp><p:nvSpPr>${cNvPrXml(el, spId)}<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr>${xfrmXml(el)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}${line}</p:spPr>` +
    `<p:txBody><a:bodyPr wrap="square" anchor="${anchor}"/><a:lstStyle/>${body}</p:txBody></p:sp>`
  );
}

function serializeLine(el: ShapeElement, spId: number): string {
  const alpha = alphaOf(el.opacity);
  const tail = el.preset === 'arrowLine' ? '<a:tailEnd type="triangle"/>' : '';
  const line = lineXml(el.stroke, Math.max(1, finiteOr(el.strokeWidth, 1)), '2563EB', alpha, tail);
  return (
    `<p:cxnSp><p:nvCxnSpPr>${cNvPrXml(el, spId)}<p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>` +
    `<p:spPr>${xfrmXml(el)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom>${line}</p:spPr></p:cxnSp>`
  );
}

function shapeFillXml(el: ShapeElement, alpha: number | undefined): string {
  if (el.fillGradient) return gradientFillXml(el.fillGradient, '2563EB', '1E40AF', alpha);
  return el.fill === 'none' ? '<a:noFill/>' : solidFillXml(el.fill, '2563EB', alpha);
}

export function serializeShapeElement(el: ShapeElement, spId: number): string {
  if (el.preset === 'line' || el.preset === 'arrowLine') return serializeLine(el, spId);
  const alpha = alphaOf(el.opacity);
  const line = lineXml(el.stroke, el.strokeWidth, '1E3A8A', alpha);
  const anchor = ANCHOR_MAP[el.verticalAlign] ?? 'ctr';
  const paragraphs = el.paragraphs.length > 0 ? serializeParagraphs(el.paragraphs, { color: 'FFFFFF', alpha }) : '<a:p/>';
  return (
    `<p:sp><p:nvSpPr>${cNvPrXml(el, spId)}<p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr>${xfrmXml(el)}<a:prstGeom prst="${PRST_MAP[el.preset] ?? 'rect'}"><a:avLst/></a:prstGeom>` +
    `${shapeFillXml(el, alpha)}${line}${el.shadow ? SHADOW : ''}</p:spPr>` +
    `<p:txBody><a:bodyPr wrap="square" anchor="${anchor}"/><a:lstStyle/>${paragraphs}</p:txBody></p:sp>`
  );
}

export function serializeImageElement(el: ImageElement, spId: number, rId: string): string {
  const alpha = alphaOf(el.opacity);
  const blip = alpha === undefined ? `<a:blip r:embed="${rId}"/>` : `<a:blip r:embed="${rId}"><a:alphaModFix amt="${clamp(alpha, 0, 100000)}"/></a:blip>`;
  const outline = el.stroke && el.stroke !== 'none' && finiteOr(el.strokeWidth, 0) > 0 ? lineXml(el.stroke, el.strokeWidth, '000000') : '';
  return (
    `<p:pic><p:nvPicPr>${cNvPrXml(el, spId, el.alt)}<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
    `<p:blipFill>${blip}<a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr>${xfrmXml(el)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${outline}</p:spPr></p:pic>`
  );
}

export function serializeChartFrame(el: SlideElement, spId: number, rId: string): string {
  return (
    `<p:graphicFrame><p:nvGraphicFramePr>${cNvPrXml(el, spId)}<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
    `${xfrmXml(el, 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">` +
    `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rId}"/></a:graphicData></a:graphic></p:graphicFrame>`
  );
}
