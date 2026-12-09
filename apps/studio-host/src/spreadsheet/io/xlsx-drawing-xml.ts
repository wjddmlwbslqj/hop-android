import { attr, childElements, findDescendants, firstChild, parseXml, textContent, type XmlElement } from '../../core/docx/xml';
import { xmlText } from '../../core/ooxml/chart-xml-primitives';
import {
  EMU_PER_PX,
  anchorPointToPx,
  anchorsToChartBox,
  extentToChartBox,
  type AnchorPoint,
  type ChartBox,
} from './xlsx-chart-geometry';
import type { Worksheet } from '../engine/workbook-model';

/**
 * `xl/drawings/drawingN.xml`: one `xdr:twoCellAnchor` + `xdr:graphicFrame` per chart.
 * Element order follows CT_TwoCellAnchor: from, to, graphicFrame, clientData.
 */

const NS_XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export interface DrawingChartItem {
  /** `cNvPr/@id`, unique within the drawing (>= 2 by Excel convention). */
  shapeId: number;
  name: string;
  /** Alt text (`cNvPr/@descr`). */
  description: string;
  /** Relationship id inside `xl/drawings/_rels/drawingN.xml.rels`. */
  rId: string;
  from: AnchorPoint;
  to: AnchorPoint;
}

function pointXml(tag: 'from' | 'to', point: AnchorPoint): string {
  return (
    `<xdr:${tag}><xdr:col>${point.col}</xdr:col><xdr:colOff>${point.colOff}</xdr:colOff>` +
    `<xdr:row>${point.row}</xdr:row><xdr:rowOff>${point.rowOff}</xdr:rowOff></xdr:${tag}>`
  );
}

function anchorXml(item: DrawingChartItem): string {
  const descr = item.description ? ` descr="${xmlText(item.description)}"` : '';
  return (
    `<xdr:twoCellAnchor editAs="oneCell">${pointXml('from', item.from)}${pointXml('to', item.to)}` +
    `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${item.shapeId}" name="${xmlText(item.name)}"${descr}/>` +
    `<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
    `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>` +
    `<a:graphic><a:graphicData uri="${NS_C}"><c:chart xmlns:c="${NS_C}" xmlns:r="${NS_R}" r:id="${xmlText(item.rId)}"/>` +
    `</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`
  );
}

export function buildDrawingXml(items: readonly DrawingChartItem[]): string {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}">${items.map(anchorXml).join('')}</xdr:wsDr>`
  );
}

export interface ParsedDrawingChart {
  rId: string;
  name: string;
  description: string;
  box: ChartBox;
}

function intText(el: XmlElement | null): number {
  const value = Number.parseInt(textContent(el).trim(), 10);
  return Number.isFinite(value) ? value : 0;
}

function readPoint(el: XmlElement | null): AnchorPoint {
  return {
    col: Math.max(0, intText(firstChild(el, 'col'))),
    colOff: intText(firstChild(el, 'colOff')),
    row: Math.max(0, intText(firstChild(el, 'row'))),
    rowOff: intText(firstChild(el, 'rowOff')),
  };
}

function readExtent(anchor: XmlElement): { cx: number; cy: number } {
  const ext = firstChild(anchor, 'ext');
  return { cx: Number(attr(ext, 'cx')) || 0, cy: Number(attr(ext, 'cy')) || 0 };
}

function readBox(anchor: XmlElement, sheet: Worksheet): ChartBox | null {
  if (anchor.local === 'twoCellAnchor') {
    return anchorsToChartBox(sheet, readPoint(firstChild(anchor, 'from')), readPoint(firstChild(anchor, 'to')));
  }
  const { cx, cy } = readExtent(anchor);
  if (anchor.local === 'oneCellAnchor') {
    return extentToChartBox(anchorPointToPx(sheet, readPoint(firstChild(anchor, 'from'))), cx, cy);
  }
  if (anchor.local === 'absoluteAnchor') {
    const pos = firstChild(anchor, 'pos');
    return extentToChartBox({ x: Number(attr(pos, 'x')) / EMU_PER_PX || 0, y: Number(attr(pos, 'y')) / EMU_PER_PX || 0 }, cx, cy);
  }
  return null;
}

/**
 * Charts of a drawing part. Anchors without a chart graphic frame (pictures, shapes, ink, chartex)
 * are skipped, so a drawing with unknown content never fails the import.
 */
export function parseDrawingCharts(rawXml: string, sheet: Worksheet): ParsedDrawingChart[] {
  const root = parseXml(rawXml);
  const out: ParsedDrawingChart[] = [];
  for (const anchor of childElements(root)) {
    const frame = findDescendants(anchor, 'graphicFrame')[0];
    const chartRef = frame ? findDescendants(frame, 'chart')[0] : undefined;
    const rId = attr(chartRef, 'r:id') ?? attr(chartRef, 'id');
    const box = readBox(anchor, sheet);
    if (!frame || !rId || !box) continue;
    const props = findDescendants(frame, 'cNvPr')[0];
    out.push({ rId, name: attr(props, 'name') ?? '', description: attr(props, 'descr') ?? '', box });
  }
  return out;
}

export interface DrawingObjectCounts {
  pictures: number;
  /** shapes, text boxes, connectors, groups, SmartArt / table frames, slicers (anything else that is not a chart) */
  shapes: number;
}

const SHAPE_ELEMENTS = new Set(['sp', 'cxnSp', 'grpSp', 'graphicFrame', 'AlternateContent', 'contentPart']);

/** Anchors of a drawing part that hold no chart: HOP cannot keep them, so the reader counts them for the open notice. */
export function countOtherDrawingObjects(rawXml: string): DrawingObjectCounts {
  const counts: DrawingObjectCounts = { pictures: 0, shapes: 0 };
  for (const anchor of childElements(parseXml(rawXml))) {
    const frame = findDescendants(anchor, 'graphicFrame')[0];
    if (frame && findDescendants(frame, 'chart').length > 0) continue;
    if (findDescendants(anchor, 'pic').length > 0) counts.pictures += 1;
    else if (anchor.children.some((c) => typeof c !== 'string' && SHAPE_ELEMENTS.has(c.local))) counts.shapes += 1;
  }
  return counts;
}
